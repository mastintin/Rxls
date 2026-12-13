use std::collections::HashSet;
use std::fs::File;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};

use rust_xlsxwriter::{Format, FormatAlign};

use crate::error::{RxlsError, RXLS_ERR_IO};
use crate::reader::{CellVal, ReaderSession};
use crate::writer::{apply_borders, apply_colors, apply_font, WriterSession};

#[derive(Debug, Clone)]
struct DbfFieldSpec {
    name: String,
    ftype: u8, // b'C', b'N', b'D', b'L', b'M', b'F', b'I', b'B'
    len: u8,
    dec: u8,
}

fn decode_bytes_ansi_or_utf8(bytes: &[u8]) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    if let Ok(s) = std::str::from_utf8(bytes) {
        return s.to_string();
    }
    #[cfg(windows)]
    unsafe {
        use windows::Win32::Globalization::{
            MultiByteToWideChar, CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS,
        };
        let wlen = MultiByteToWideChar(CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0), bytes, None);
        if wlen > 0 {
            let mut wide = vec![0u16; wlen as usize];
            let written = MultiByteToWideChar(
                CP_ACP,
                MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0),
                bytes,
                Some(&mut wide),
            );
            if written > 0 {
                return String::from_utf16_lossy(&wide[..written as usize]);
            }
        }
    }
    bytes.iter().map(|&b| b as char).collect()
}

fn sanitize_dbf_field_names(raw_headers: &[CellVal], ncols: usize, has_header: bool) -> Vec<String> {
    let mut used = HashSet::new();
    let mut out = Vec::with_capacity(ncols);

    for idx in 0..ncols {
        let raw = if has_header {
            raw_headers
                .get(idx)
                .map(|c| c.as_string())
                .unwrap_or_default()
        } else {
            String::new()
        };

        let mut clean = String::new();
        for ch in raw.trim().chars() {
            let mapped = match ch {
                'á' | 'à' | 'ä' | 'â' | 'Á' | 'À' | 'Ä' | 'Â' => 'A',
                'é' | 'è' | 'ë' | 'ê' | 'É' | 'È' | 'Ë' | 'Ê' => 'E',
                'í' | 'ì' | 'ï' | 'î' | 'Í' | 'Ì' | 'Ï' | 'Î' => 'I',
                'ó' | 'ò' | 'ö' | 'ô' | 'Ó' | 'Ò' | 'Ö' | 'Ô' => 'O',
                'ú' | 'ù' | 'ü' | 'û' | 'Ú' | 'Ù' | 'Ü' | 'Û' => 'U',
                'ñ' | 'Ñ' => 'N',
                'ç' | 'Ç' => 'C',
                c if c.is_ascii_alphanumeric() => c.to_ascii_uppercase(),
                ' ' | '-' | '_' | '.' | '/' => '_',
                _ => continue,
            };
            if clean.is_empty() && mapped.is_ascii_digit() {
                clean.push('F');
            }
            if mapped == '_' && clean.ends_with('_') {
                continue;
            }
            clean.push(mapped);
            if clean.len() == 10 {
                break;
            }
        }
        let clean = clean.trim_matches('_').to_string();
        let base = if clean.is_empty() || clean.chars().next().unwrap().is_ascii_digit() {
            format!("FIELD_{}", idx + 1)
        } else {
            clean
        };
        let base_trunc: String = base.chars().take(10).collect();

        let mut candidate = base_trunc.clone();
        let mut seq = 2usize;
        while !used.insert(candidate.clone()) {
            let suffix = format!("_{seq}");
            let keep = 10usize.saturating_sub(suffix.len());
            let prefix: String = base_trunc.chars().take(keep).collect();
            candidate = format!("{prefix}{suffix}");
            seq += 1;
        }
        out.push(candidate);
    }
    out
}

fn parse_iso_date_ymd(s: &str) -> Option<(i32, i32, i32)> {
    let t = s.trim();
    let date_part = if t.len() >= 10 { &t[..10] } else { return None };
    let bytes = date_part.as_bytes();
    if bytes[4] != b'-' || bytes[7] != b'-' {
        return None;
    }
    let y = date_part[0..4].parse::<i32>().ok()?;
    let m = date_part[5..7].parse::<i32>().ok()?;
    let d = date_part[8..10].parse::<i32>().ok()?;
    if (1900..=9999).contains(&y) && (1..=12).contains(&m) && (1..=31).contains(&d) {
        Some((y, m, d))
    } else {
        None
    }
}

fn infer_dbf_field(name: String, col_idx: usize, rows: &[Vec<CellVal>]) -> DbfFieldSpec {
    let mut non_empty = 0usize;
    let mut all_bool = true;
    let mut all_date = true;
    let mut all_num = true;
    let mut max_str_bytes = 0usize;
    let mut max_int_digits = 1usize;
    let mut max_dec_digits = 0usize;
    let mut has_neg = false;

    for row in rows {
        let cell = row.get(col_idx).unwrap_or(&CellVal::Empty);
        if matches!(cell, CellVal::Empty) {
            continue;
        }
        non_empty += 1;
        let text = cell.as_string();
        max_str_bytes = max_str_bytes.max(text.len());

        match cell {
            CellVal::Empty => {}
            CellVal::Bool(_) => {
                all_date = false;
                all_num = false;
            }
            CellVal::Int(i) => {
                all_bool = false;
                all_date = false;
                if *i < 0 {
                    has_neg = true;
                }
                let digits = i.unsigned_abs().to_string().len();
                max_int_digits = max_int_digits.max(digits);
            }
            CellVal::Float(f) => {
                all_bool = false;
                all_date = false;
                if !f.is_finite() {
                    all_num = false;
                } else {
                    if *f < 0.0 {
                        has_neg = true;
                    }
                    let int_part = f.abs().trunc() as u128;
                    let digits = int_part.to_string().len();
                    max_int_digits = max_int_digits.max(digits);
                    if f.fract() != 0.0 {
                        let formatted = format!("{:.6}", f.abs().fract());
                        let trimmed = formatted.trim_end_matches('0');
                        let decs = trimmed.len().saturating_sub(2);
                        max_dec_digits = max_dec_digits.max(decs.clamp(1, 6));
                    }
                }
            }
            CellVal::DateTimeIso(dt) => {
                all_bool = false;
                all_num = false;
                if dt.trim().len() != 10 || parse_iso_date_ymd(dt).is_none() {
                    all_date = false;
                }
            }
            CellVal::Str(s) => {
                all_bool = false;
                all_num = false;
                if s.trim().len() != 10 || parse_iso_date_ymd(s).is_none() {
                    all_date = false;
                }
            }
            CellVal::Err(_) => {
                all_bool = false;
                all_num = false;
                all_date = false;
            }
        }
    }

    if non_empty == 0 {
        return DbfFieldSpec {
            name,
            ftype: b'C',
            len: 20,
            dec: 0,
        };
    }
    if all_bool {
        return DbfFieldSpec {
            name,
            ftype: b'L',
            len: 1,
            dec: 0,
        };
    }
    if all_date {
        return DbfFieldSpec {
            name,
            ftype: b'D',
            len: 8,
            dec: 0,
        };
    }
    if all_num {
        let sign_extra = if has_neg { 1 } else { 0 };
        let dec = max_dec_digits.min(6);
        let dot_extra = if dec > 0 { 1 } else { 0 };
        let total_len = (max_int_digits + sign_extra + dot_extra + dec).clamp(1, 19);
        return DbfFieldSpec {
            name,
            ftype: b'N',
            len: total_len as u8,
            dec: dec as u8,
        };
    }
    if max_str_bytes > 254 {
        return DbfFieldSpec {
            name,
            ftype: b'M',
            len: 10,
            dec: 0,
        };
    }

    DbfFieldSpec {
        name,
        ftype: b'C',
        len: max_str_bytes.clamp(1, 254) as u8,
        dec: 0,
    }
}

/// Imports an Excel / ODS worksheet directly into a Harbour-compatible `.dbf`
/// (and `.fpt` FoxPro/DBFCDX memo file when text exceeds 254 bytes).
pub fn import_sheet_to_dbf(
    xls_path: &Path,
    sheet_idx: i32,
    dbf_path: &Path,
    has_header: bool,
) -> Result<i32, RxlsError> {
    let mut reader = ReaderSession::open(xls_path)?;
    if sheet_idx >= 0 {
        reader.select_sheet(sheet_idx)?;
    }
    let grid = reader.extract_grid();
    let ncols = grid.iter().map(|r| r.len()).max().unwrap_or(0);
    if grid.is_empty() || ncols == 0 {
        return Ok(0);
    }

    let names = sanitize_dbf_field_names(&grid[0], ncols, has_header);
    let start_row = if has_header { 1 } else { 0 };
    let data_rows: Vec<Vec<CellVal>> = grid[start_row..]
        .iter()
        .filter(|r| !r.iter().all(|c| matches!(c, CellVal::Empty)))
        .cloned()
        .collect();

    let specs: Vec<DbfFieldSpec> = names
        .into_iter()
        .enumerate()
        .map(|(i, n)| infer_dbf_field(n, i, &data_rows))
        .collect();

    let has_memo = specs.iter().any(|s| s.ftype == b'M');
    let dbf_ver: u8 = if has_memo { 0xF5 } else { 0x03 };
    let header_len: u16 = (32 + specs.len() * 32 + 1) as u16;
    let record_len: u16 = (1 + specs.iter().map(|s| s.len as usize).sum::<usize>()) as u16;
    let num_records = data_rows.len() as u32;

    // Prepare optional .fpt memo buffer (512-byte header, 64-byte blocks)
    const FPT_BLOCK_SIZE: usize = 64;
    let mut fpt_buf: Vec<u8> = if has_memo {
        vec![0u8; 512]
    } else {
        Vec::new()
    };
    let mut next_fpt_block: u32 = 8; // 512 / 64 = block 8 is first data block

    let mut dbf_out = Vec::with_capacity(header_len as usize + (num_records as usize) * (record_len as usize) + 1);

    // 32-byte DBF file header
    let mut hdr = [0u8; 32];
    hdr[0] = dbf_ver;
    hdr[1] = 26; // 2026 - 2000 (YY)
    hdr[2] = 12; // MM
    hdr[3] = 9;  // DD
    hdr[4..8].copy_from_slice(&num_records.to_le_bytes());
    hdr[8..10].copy_from_slice(&header_len.to_le_bytes());
    hdr[10..12].copy_from_slice(&record_len.to_le_bytes());
    hdr[29] = 0x03; // Windows ANSI / UTF-8 codepage marker
    dbf_out.extend_from_slice(&hdr);

    // 32-byte field descriptors
    for spec in &specs {
        let mut fdesc = [0u8; 32];
        let name_bytes = spec.name.as_bytes();
        let copy_len = name_bytes.len().min(10);
        fdesc[..copy_len].copy_from_slice(&name_bytes[..copy_len]);
        fdesc[11] = spec.ftype;
        fdesc[16] = spec.len;
        fdesc[17] = spec.dec;
        dbf_out.extend_from_slice(&fdesc);
    }
    dbf_out.push(0x0D); // Header terminator

    // Write records
    for row in &data_rows {
        dbf_out.push(b' '); // Active (not deleted) record flag
        for (c, spec) in specs.iter().enumerate() {
            let cell = row.get(c).unwrap_or(&CellVal::Empty);
            let flen = spec.len as usize;
            match spec.ftype {
                b'L' => {
                    let ch = match cell {
                        CellVal::Empty => b' ',
                        _ if cell.as_bool() => b'T',
                        _ => b'F',
                    };
                    dbf_out.push(ch);
                }
                b'D' => {
                    let s = cell.as_string();
                    if let Some((y, m, d)) = parse_iso_date_ymd(&s) {
                        let ymd = format!("{y:04}{m:02}{d:02}");
                        dbf_out.extend_from_slice(&ymd.as_bytes()[..8]);
                    } else {
                        dbf_out.extend_from_slice(b"        ");
                    }
                }
                b'N' => {
                    if matches!(cell, CellVal::Empty) {
                        dbf_out.extend(std::iter::repeat_n(b' ', flen));
                    } else {
                        let num = cell.as_f64();
                        let formatted = if spec.dec > 0 {
                            format!("{:>width$.prec$}", num, width = flen, prec = spec.dec as usize)
                        } else {
                            format!("{:>width$.0}", num, width = flen)
                        };
                        let bytes = formatted.as_bytes();
                        if bytes.len() <= flen {
                            let pad = flen - bytes.len();
                            dbf_out.extend(std::iter::repeat_n(b' ', pad));
                            dbf_out.extend_from_slice(bytes);
                        } else {
                            dbf_out.extend(std::iter::repeat_n(b'*', flen));
                        }
                    }
                }
                b'M' => {
                    let text = cell.as_string();
                    if text.is_empty() {
                        dbf_out.extend_from_slice(b"          ");
                    } else {
                        let block_no = next_fpt_block;
                        let payload = text.as_bytes();
                        let total_entry = 8 + payload.len();
                        let blocks_needed = total_entry.div_ceil(FPT_BLOCK_SIZE);
                        let padded_len = blocks_needed * FPT_BLOCK_SIZE;

                        fpt_buf.extend_from_slice(&1u32.to_be_bytes()); // Type 1 = Text memo
                        fpt_buf.extend_from_slice(&(payload.len() as u32).to_be_bytes());
                        fpt_buf.extend_from_slice(payload);
                        fpt_buf.extend(std::iter::repeat_n(0u8, padded_len - total_entry));

                        next_fpt_block += blocks_needed as u32;
                        let blk_str = format!("{block_no:>10}");
                        dbf_out.extend_from_slice(&blk_str.as_bytes()[..10]);
                    }
                }
                _ => {
                    // Character 'C'
                    let text = cell.as_string();
                    let bytes = text.as_bytes();
                    if bytes.len() >= flen {
                        // Avoid splitting mid-UTF-8 codepoint if UTF-8
                        let mut cut = flen;
                        while cut > 0 && !text.is_char_boundary(cut) {
                            cut -= 1;
                        }
                        dbf_out.extend_from_slice(&bytes[..cut]);
                        dbf_out.extend(std::iter::repeat_n(b' ', flen - cut));
                    } else {
                        dbf_out.extend_from_slice(bytes);
                        dbf_out.extend(std::iter::repeat_n(b' ', flen - bytes.len()));
                    }
                }
            }
        }
    }
    dbf_out.push(0x1A); // EOF marker

    let mut dbf_file = File::create(dbf_path)?;
    dbf_file.write_all(&dbf_out)?;

    if has_memo {
        fpt_buf[0..4].copy_from_slice(&next_fpt_block.to_be_bytes());
        fpt_buf[6..8].copy_from_slice(&(FPT_BLOCK_SIZE as u16).to_be_bytes());
        let fpt_path = dbf_path.with_extension("fpt");
        let mut fpt_file = File::create(fpt_path)?;
        fpt_file.write_all(&fpt_buf)?;
    }

    Ok(num_records as i32)
}

fn find_memo_companion(dbf_path: &Path) -> Option<(PathBuf, bool)> {
    // Returns (path, is_fpt); false = .dbt
    for (ext, is_fpt) in [("fpt", true), ("FPT", true), ("dbt", false), ("DBT", false)] {
        let candidate = dbf_path.with_extension(ext);
        if candidate.exists() {
            return Some((candidate, is_fpt));
        }
    }
    None
}

fn read_memo_text(memo_data: &[u8], is_fpt: bool, block_idx: usize) -> String {
    if block_idx == 0 || memo_data.is_empty() {
        return String::new();
    }
    if is_fpt {
        if memo_data.len() < 8 {
            return String::new();
        }
        let mut bsize = u16::from_be_bytes([memo_data[6], memo_data[7]]) as usize;
        if bsize == 0 {
            bsize = 64;
        }
        let start = block_idx.saturating_mul(bsize);
        if start + 8 > memo_data.len() {
            return String::new();
        }
        let mlen = u32::from_be_bytes([
            memo_data[start + 4],
            memo_data[start + 5],
            memo_data[start + 6],
            memo_data[start + 7],
        ]) as usize;
        let end = (start + 8 + mlen).min(memo_data.len());
        decode_bytes_ansi_or_utf8(&memo_data[start + 8..end])
    } else {
        // dBase III/IV .dbt (512-byte blocks terminated by 0x1A)
        let start = block_idx.saturating_mul(512);
        if start >= memo_data.len() {
            return String::new();
        }
        let slice = &memo_data[start..];
        let end = slice.iter().position(|&b| b == 0x1A || b == 0).unwrap_or(slice.len());
        decode_bytes_ansi_or_utf8(&slice[..end])
    }
}

/// Exports a `.dbf` file (and optional `.fpt` / `.dbt` memos) directly into a styled `.xlsx`.
pub fn export_dbf_to_xlsx(
    dbf_path: &Path,
    xlsx_path: &Path,
    sheet_name: Option<&str>,
    skip_deleted: bool,
) -> Result<i32, RxlsError> {
    let mut raw = Vec::new();
    File::open(dbf_path)?.read_to_end(&mut raw)?;
    if raw.len() < 33 {
        return Err(RxlsError::new(RXLS_ERR_IO, "Invalid or truncated DBF file"));
    }

    let nrecs = u32::from_le_bytes([raw[4], raw[5], raw[6], raw[7]]) as usize;
    let hlen = u16::from_le_bytes([raw[8], raw[9]]) as usize;
    let rlen = u16::from_le_bytes([raw[10], raw[11]]) as usize;
    if hlen > raw.len() || rlen == 0 {
        return Err(RxlsError::new(RXLS_ERR_IO, "Corrupt DBF header geometry"));
    }

    let mut fields = Vec::new();
    let mut pos = 32usize;
    while pos + 32 <= hlen && raw[pos] != 0x0D {
        let fslice = &raw[pos..pos + 32];
        let name_end = fslice[..11].iter().position(|&b| b == 0).unwrap_or(11);
        let name = String::from_utf8_lossy(&fslice[..name_end]).trim().to_string();
        fields.push(DbfFieldSpec {
            name,
            ftype: fslice[11],
            len: fslice[16],
            dec: fslice[17],
        });
        pos += 32;
    }

    if fields.is_empty() {
        return Ok(0);
    }

    let memo_companion = if fields.iter().any(|f| f.ftype == b'M') {
        if let Some((mpath, is_fpt)) = find_memo_companion(dbf_path) {
            std::fs::read(mpath).ok().map(|bytes| (bytes, is_fpt))
        } else {
            None
        }
    } else {
        None
    };

    let mut writer = WriterSession::new(false);
    let s_idx = writer.add_sheet(sheet_name)?;

    // Header format
    let hdr_fmt = writer.create_format();
    if let Ok(f) = writer.get_format_mut(hdr_fmt) {
        apply_font(f, None, 11.0, 1, 0, 0);
        apply_colors(f, 0xFFFFFF, 0x1F4E78);
        *f = f.clone().set_align(FormatAlign::Center);
        apply_borders(f, 1, 1, 1, 1, -1);
    }

    // Per-column numeric format handles if dec > 0
    let mut col_num_fmts = vec![-1i32; fields.len()];
    for (c, fld) in fields.iter().enumerate() {
        writer.write_string(s_idx, 0, c as u16, &fld.name, hdr_fmt)?;
        if matches!(fld.ftype, b'N' | b'F' | b'B') && fld.dec > 0 {
            let zeros = "0".repeat(fld.dec as usize);
            let pattern = format!("#,##0.{zeros}");
            let fid = writer.create_format();
            if let Ok(f) = writer.get_format_mut(fid) {
                *f = Format::new().set_num_format(&pattern);
            }
            col_num_fmts[c] = fid;
        }
    }

    let mut row_out = 1u32;
    for rec_idx in 0..nrecs {
        let rec_start = hlen + rec_idx * rlen;
        if rec_start + rlen > raw.len() {
            break;
        }
        let rec = &raw[rec_start..rec_start + rlen];
        if skip_deleted && rec[0] == b'*' {
            continue;
        }

        let mut foff = 1usize;
        for (c, fld) in fields.iter().enumerate() {
            let flen = fld.len as usize;
            if foff + flen > rec.len() {
                break;
            }
            let raw_val = &rec[foff..foff + flen];
            foff += flen;

            match fld.ftype {
                b'C' => {
                    let trimmed_end = raw_val
                        .iter()
                        .rposition(|&b| b != b' ' && b != 0)
                        .map(|p| p + 1)
                        .unwrap_or(0);
                    if trimmed_end > 0 {
                        let s = decode_bytes_ansi_or_utf8(&raw_val[..trimmed_end]);
                        writer.write_string(s_idx, row_out, c as u16, &s, -1)?;
                    }
                }
                b'N' | b'F' => {
                    let s = String::from_utf8_lossy(raw_val);
                    let t = s.trim();
                    if !t.is_empty() {
                        if let Ok(v) = t.parse::<f64>() {
                            writer.write_number(s_idx, row_out, c as u16, v, col_num_fmts[c])?;
                        }
                    }
                }
                b'I' if flen == 4 => {
                    let v = i32::from_le_bytes([raw_val[0], raw_val[1], raw_val[2], raw_val[3]]);
                    writer.write_number(s_idx, row_out, c as u16, v as f64, -1)?;
                }
                b'B' if flen == 8 => {
                    let v = f64::from_le_bytes([
                        raw_val[0], raw_val[1], raw_val[2], raw_val[3], raw_val[4], raw_val[5],
                        raw_val[6], raw_val[7],
                    ]);
                    if v.is_finite() {
                        writer.write_number(s_idx, row_out, c as u16, v, col_num_fmts[c])?;
                    }
                }
                b'D' if flen == 8 => {
                    let s = String::from_utf8_lossy(raw_val);
                    let t = s.trim();
                    if t.len() == 8 {
                        if let (Ok(y), Ok(m), Ok(d)) = (
                            t[0..4].parse::<i32>(),
                            t[4..6].parse::<i32>(),
                            t[6..8].parse::<i32>(),
                        ) {
                            if y >= 1900 {
                                writer.write_date(s_idx, row_out, c as u16, y, m, d, -1)?;
                            }
                        }
                    }
                }
                b'L' if !raw_val.is_empty() => {
                    let ch = raw_val[0];
                    if ch != b' ' && ch != b'?' && ch != 0 {
                        let b = matches!(ch, b'T' | b't' | b'Y' | b'y' | b'1');
                        writer.write_boolean(s_idx, row_out, c as u16, b, -1)?;
                    }
                }
                b'M' => {
                    let blk_idx = if flen == 4 {
                        u32::from_le_bytes([raw_val[0], raw_val[1], raw_val[2], raw_val[3]])
                            as usize
                    } else {
                        String::from_utf8_lossy(raw_val)
                            .trim()
                            .parse::<usize>()
                            .unwrap_or(0)
                    };
                    if blk_idx > 0 {
                        if let Some((ref mbytes, is_fpt)) = memo_companion {
                            let mtext = read_memo_text(mbytes, is_fpt, blk_idx);
                            if !mtext.is_empty() {
                                writer.write_string(s_idx, row_out, c as u16, &mtext, -1)?;
                            }
                        }
                    }
                }
                _ => {
                    let s = decode_bytes_ansi_or_utf8(raw_val).trim().to_string();
                    if !s.is_empty() {
                        writer.write_string(s_idx, row_out, c as u16, &s, -1)?;
                    }
                }
            }
        }
        row_out += 1;
    }

    let exported = (row_out - 1) as i32;
    writer.freeze_panes(s_idx, 1, 0)?;
    if exported > 0 && !fields.is_empty() {
        writer.autofilter(s_idx, 0, 0, row_out - 1, (fields.len() - 1) as u16)?;
    }
    writer.autofit(s_idx)?;
    writer.save(xlsx_path)?;

    Ok(exported)
}
