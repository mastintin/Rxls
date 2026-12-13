pub mod dbf_bridge;
pub mod error;
pub mod reader;
pub mod sqlite_bridge;
pub mod writer;

use std::ffi::{c_char, c_void, CStr};
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::PathBuf;

use crate::dbf_bridge::{export_dbf_to_xlsx, import_sheet_to_dbf};
use crate::error::{
    clear_last_error, get_last_error, record_error, set_last_error, RxlsError,
    RXLS_ERR_INTERNAL, RXLS_ERR_INVALID_ARG, RXLS_ERR_OUT_OF_RANGE, RXLS_OK,
};
use crate::reader::ReaderSession;
use crate::sqlite_bridge::{export_sqlite_to_xlsx, import_sheet_to_sqlite};
use crate::writer::{
    apply_align, apply_borders, apply_colors, apply_font, apply_num_format, WriterSession,
};

const VERSION_CSTR: &[u8] = concat!(env!("CARGO_PKG_VERSION"), "\0").as_bytes();
const EXCEL_MAX_COL: u32 = 16_383; // XFD

/// Decodes a null-terminated C string coming from Harbour / FiveWin / C.
/// First tries UTF-8; if invalid UTF-8, falls back to Windows active ANSI codepage (`CP_ACP`),
/// ensuring accented paths & Spanish/European text from classic ANSI FiveWin apps work seamlessly.
unsafe fn decode_c_str(ptr: *const c_char) -> Option<String> {
    if ptr.is_null() {
        return None;
    }
    let bytes = CStr::from_ptr(ptr).to_bytes();
    if bytes.is_empty() {
        return Some(String::new());
    }
    if let Ok(utf8) = std::str::from_utf8(bytes) {
        return Some(utf8.to_string());
    }

    #[cfg(windows)]
    {
        use windows::Win32::Globalization::{
            MultiByteToWideChar, CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS,
        };
        let len = MultiByteToWideChar(CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0), bytes, None);
        if len > 0 {
            let mut wide = vec![0u16; len as usize];
            let written = MultiByteToWideChar(
                CP_ACP,
                MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0),
                bytes,
                Some(&mut wide),
            );
            if written > 0 {
                return Some(String::from_utf16_lossy(&wide[..written as usize]));
            }
        }
    }

    Some(bytes.iter().map(|&b| b as char).collect())
}

unsafe fn write_utf8_buffer(text: &str, out_buf: *mut c_char, buf_len: u32) -> i32 {
    let bytes = text.as_bytes();
    if out_buf.is_null() || buf_len == 0 {
        return bytes.len() as i32;
    }
    let max_copy = (buf_len as usize).saturating_sub(1);
    let to_copy = bytes.len().min(max_copy);
    if to_copy > 0 {
        std::ptr::copy_nonoverlapping(bytes.as_ptr(), out_buf as *mut u8, to_copy);
    }
    *out_buf.add(to_copy) = 0;
    to_copy as i32
}

fn check_col(col: u32) -> Result<u16, RxlsError> {
    if col > EXCEL_MAX_COL {
        Err(RxlsError::new(
            RXLS_ERR_OUT_OF_RANGE,
            format!("Column index {col} exceeds Excel limit ({EXCEL_MAX_COL})"),
        ))
    } else {
        Ok(col as u16)
    }
}

fn ffi_guard<F: FnOnce() -> Result<i32, RxlsError>>(f: F) -> i32 {
    clear_last_error();
    match catch_unwind(AssertUnwindSafe(f)) {
        Ok(Ok(val)) => val,
        Ok(Err(err)) => record_error(err),
        Err(_) => {
            set_last_error("Internal panic caught across FFI boundary");
            RXLS_ERR_INTERNAL
        }
    }
}

// ============================================================================
// Version & Diagnostics
// ============================================================================

#[no_mangle]
pub extern "system" fn rxls_version() -> *const c_char {
    VERSION_CSTR.as_ptr() as *const c_char
}

#[no_mangle]
pub unsafe extern "system" fn rxls_last_error(out_buf: *mut c_char, buf_len: u32) -> i32 {
    let msg = get_last_error();
    write_utf8_buffer(&msg, out_buf, buf_len)
}

// ============================================================================
// Workbook & Worksheets (Writer)
// ============================================================================

#[no_mangle]
pub extern "system" fn rxls_wb_create(constant_memory: i32) -> *mut c_void {
    clear_last_error();
    match catch_unwind(|| Box::new(WriterSession::new(constant_memory != 0))) {
        Ok(sess) => Box::into_raw(sess) as *mut c_void,
        Err(_) => {
            set_last_error("Panic creating WriterSession");
            std::ptr::null_mut()
        }
    }
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_close(wb: *mut c_void) {
    if !wb.is_null() {
        let _ = catch_unwind(AssertUnwindSafe(|| {
            drop(Box::from_raw(wb as *mut WriterSession));
        }));
    }
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_save(wb: *mut c_void, path: *const c_char) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let file_str = decode_c_str(path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty output file path"))?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.save(&PathBuf::from(file_str))?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_set_properties(
    wb: *mut c_void,
    title: *const c_char,
    author: *const c_char,
    subject: *const c_char,
    company: *const c_char,
    comment: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let t = decode_c_str(title);
        let a = decode_c_str(author);
        let s = decode_c_str(subject);
        let c = decode_c_str(company);
        let cm = decode_c_str(comment);
        sess.set_properties(
            t.as_deref(),
            a.as_deref(),
            s.as_deref(),
            c.as_deref(),
            cm.as_deref(),
        );
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_add_vba_project(wb: *mut c_void, path: *const c_char) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let p = decode_c_str(path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty VBA project path"))?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.add_vba_project(&PathBuf::from(p))?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_add_sheet(wb: *mut c_void, name: *const c_char) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let n = decode_c_str(name);
        sess.add_sheet(n.as_deref())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_sheet_count(wb: *mut c_void) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        Ok(sess.sheet_count())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_set_sheet_name(
    wb: *mut c_void,
    sheet_idx: i32,
    name: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let n = decode_c_str(name)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty sheet name"))?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.set_sheet_name(sheet_idx, &n)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_wb_set_tab_color(
    wb: *mut c_void,
    sheet_idx: i32,
    rgb_hex: u32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.set_tab_color(sheet_idx, rgb_hex)?;
        Ok(RXLS_OK)
    })
}

// ============================================================================
// Formats
// ============================================================================

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_create(wb: *mut c_void) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        Ok(sess.create_format())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_clone(wb: *mut c_void, src_fmt_id: i32) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.clone_format(src_fmt_id)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_set_font(
    wb: *mut c_void,
    fmt_id: i32,
    font_name: *const c_char,
    font_size: f64,
    bold: i32,
    italic: i32,
    underline: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let fname = decode_c_str(font_name);
        let fmt = sess.get_format_mut(fmt_id)?;
        apply_font(fmt, fname.as_deref(), font_size, bold, italic, underline);
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_set_colors(
    wb: *mut c_void,
    fmt_id: i32,
    fg_rgb: i32,
    bg_rgb: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let fmt = sess.get_format_mut(fmt_id)?;
        apply_colors(fmt, fg_rgb, bg_rgb);
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_set_align(
    wb: *mut c_void,
    fmt_id: i32,
    h_align: i32,
    v_align: i32,
    wrap_text: i32,
    rotation: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let fmt = sess.get_format_mut(fmt_id)?;
        apply_align(fmt, h_align, v_align, wrap_text, rotation);
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_set_border(
    wb: *mut c_void,
    fmt_id: i32,
    left: i32,
    right: i32,
    top: i32,
    bottom: i32,
    border_rgb: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        let fmt = sess.get_format_mut(fmt_id)?;
        apply_borders(fmt, left, right, top, bottom, border_rgb);
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_fmt_set_num_format(
    wb: *mut c_void,
    fmt_id: i32,
    num_fmt: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let nf = decode_c_str(num_fmt).unwrap_or_default();
        let sess = &mut *(wb as *mut WriterSession);
        let fmt = sess.get_format_mut(fmt_id)?;
        apply_num_format(fmt, &nf);
        Ok(RXLS_OK)
    })
}

// ============================================================================
// Worksheet Cell & Layout Operations
// ============================================================================

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_string(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    text: *const c_char,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let s = decode_c_str(text).unwrap_or_default();
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_string(sheet_idx, row, c, &s, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_number(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    value: f64,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_number(sheet_idx, row, c, value, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_boolean(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    value: i32,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_boolean(sheet_idx, row, c, value != 0, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_date(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    year: i32,
    month: i32,
    day: i32,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_date(sheet_idx, row, c, year, month, day, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_datetime(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    year: i32,
    month: i32,
    day: i32,
    hour: i32,
    min: i32,
    sec: i32,
    milli: i32,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_datetime(
            sheet_idx, row, c, year, month, day, hour, min, sec, milli, fmt_id,
        )?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_formula(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    formula: *const c_char,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let fml = decode_c_str(formula).unwrap_or_default();
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_formula(sheet_idx, row, c, &fml, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_blank(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_blank(sheet_idx, row, c, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_write_url(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    url: *const c_char,
    text: *const c_char,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let u = decode_c_str(url)
            .filter(|s| !s.is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty URL"))?;
        let t = decode_c_str(text);
        let sess = &mut *(wb as *mut WriterSession);
        sess.write_url(sheet_idx, row, c, &u, t.as_deref(), fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_insert_note(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    text: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let t = decode_c_str(text).unwrap_or_default();
        let sess = &mut *(wb as *mut WriterSession);
        sess.insert_note(sheet_idx, row, c, &t)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_insert_image(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
    image_path: *const c_char,
    scale_w: f64,
    scale_h: f64,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let p = decode_c_str(image_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty image path"))?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.insert_image(sheet_idx, row, c, &PathBuf::from(p), scale_w, scale_h)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_merge_range(
    wb: *mut c_void,
    sheet_idx: i32,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
    text: *const c_char,
    fmt_id: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let col1 = check_col(c1)?;
        let col2 = check_col(c2)?;
        let t = decode_c_str(text).unwrap_or_default();
        let sess = &mut *(wb as *mut WriterSession);
        sess.merge_range(sheet_idx, r1, col1, r2, col2, &t, fmt_id)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_set_column_width(
    wb: *mut c_void,
    sheet_idx: i32,
    c1: u32,
    c2: u32,
    width: f64,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let col1 = check_col(c1)?;
        let col2 = check_col(c2)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.set_column_width(sheet_idx, col1, col2, width)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_set_row_height(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    height: f64,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.set_row_height(sheet_idx, row, height)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_autofit(wb: *mut c_void, sheet_idx: i32) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.autofit(sheet_idx)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_freeze_panes(
    wb: *mut c_void,
    sheet_idx: i32,
    row: u32,
    col: u32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let c = check_col(col)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.freeze_panes(sheet_idx, row, c)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_autofilter(
    wb: *mut c_void,
    sheet_idx: i32,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let col1 = check_col(c1)?;
        let col2 = check_col(c2)?;
        let sess = &mut *(wb as *mut WriterSession);
        sess.autofilter(sheet_idx, r1, col1, r2, col2)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_add_table(
    wb: *mut c_void,
    sheet_idx: i32,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
    name: *const c_char,
    headers_sep: *const c_char,
    total_row: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let col1 = check_col(c1)?;
        let col2 = check_col(c2)?;
        let n = decode_c_str(name);
        let h = decode_c_str(headers_sep);
        let sess = &mut *(wb as *mut WriterSession);
        sess.add_table(
            sheet_idx,
            r1,
            col1,
            r2,
            col2,
            n.as_deref(),
            h.as_deref(),
            total_row != 0,
        )?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_add_chart(
    wb: *mut c_void,
    sheet_idx: i32,
    insert_row: u32,
    insert_col: u32,
    chart_type: i32,
    title: *const c_char,
    cats_range: *const c_char,
    vals_range: *const c_char,
    series_name: *const c_char,
    width_px: u32,
    height_px: u32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let ic = check_col(insert_col)?;
        let t = decode_c_str(title);
        let cr = decode_c_str(cats_range);
        let vr = decode_c_str(vals_range).unwrap_or_default();
        let sn = decode_c_str(series_name);
        let sess = &mut *(wb as *mut WriterSession);
        sess.add_chart(
            sheet_idx,
            insert_row,
            ic,
            chart_type,
            t.as_deref(),
            cr.as_deref(),
            &vr,
            sn.as_deref(),
            width_px,
            height_px,
        )?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_setup_page(
    wb: *mut c_void,
    sheet_idx: i32,
    landscape: i32,
    paper_size: i32,
    fit_w: i32,
    fit_h: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.setup_page(sheet_idx, landscape != 0, paper_size, fit_w, fit_h)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_protect(
    wb: *mut c_void,
    sheet_idx: i32,
    password: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let pw = decode_c_str(password);
        let sess = &mut *(wb as *mut WriterSession);
        sess.protect_sheet(sheet_idx, pw.as_deref())?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_ws_set_gridlines(
    wb: *mut c_void,
    sheet_idx: i32,
    visible: i32,
) -> i32 {
    ffi_guard(|| {
        if wb.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null workbook handle"));
        }
        let sess = &mut *(wb as *mut WriterSession);
        sess.set_gridlines(sheet_idx, visible != 0)?;
        Ok(RXLS_OK)
    })
}

// ============================================================================
// Universal Reader (.xls, .xlsx, .xlsm, .xlsb, .ods)
// ============================================================================

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_open(path: *const c_char) -> *mut c_void {
    clear_last_error();
    match catch_unwind(AssertUnwindSafe(|| -> Result<*mut c_void, RxlsError> {
        let p = decode_c_str(path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty spreadsheet path"))?;
        let sess = ReaderSession::open(&PathBuf::from(p))?;
        Ok(Box::into_raw(Box::new(sess)) as *mut c_void)
    })) {
        Ok(Ok(ptr)) => ptr,
        Ok(Err(e)) => {
            record_error(e);
            std::ptr::null_mut()
        }
        Err(_) => {
            set_last_error("Internal panic opening spreadsheet");
            std::ptr::null_mut()
        }
    }
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_close(rd: *mut c_void) {
    if !rd.is_null() {
        let _ = catch_unwind(AssertUnwindSafe(|| {
            drop(Box::from_raw(rd as *mut ReaderSession));
        }));
    }
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_sheet_count(rd: *mut c_void) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        Ok(sess.sheet_count())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_sheet_name(
    rd: *mut c_void,
    sheet_idx: i32,
    out_buf: *mut c_char,
    buf_len: u32,
) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        let name = sess.sheet_name(sheet_idx)?;
        Ok(write_utf8_buffer(name, out_buf, buf_len))
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_select_sheet(rd: *mut c_void, sheet_idx: i32) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &mut *(rd as *mut ReaderSession);
        sess.select_sheet(sheet_idx)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_select_sheet_by_name(
    rd: *mut c_void,
    name: *const c_char,
) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let n = decode_c_str(name)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty sheet name"))?;
        let sess = &mut *(rd as *mut ReaderSession);
        sess.select_sheet_by_name(&n)?;
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_dimensions(
    rd: *mut c_void,
    out_rows: *mut u32,
    out_cols: *mut u32,
) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        let (rows, cols) = sess.dimensions();
        if !out_rows.is_null() {
            *out_rows = rows;
        }
        if !out_cols.is_null() {
            *out_cols = cols;
        }
        Ok(RXLS_OK)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_cell_type(rd: *mut c_void, row: u32, col: u32) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        Ok(sess.cell_val(row, col).cell_type())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_cell_string(
    rd: *mut c_void,
    row: u32,
    col: u32,
    out_buf: *mut c_char,
    buf_len: u32,
) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        let s = sess.cell_val(row, col).as_string();
        Ok(write_utf8_buffer(&s, out_buf, buf_len))
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_cell_number(rd: *mut c_void, row: u32, col: u32) -> f64 {
    if rd.is_null() {
        return 0.0;
    }
    catch_unwind(AssertUnwindSafe(|| {
        let sess = &*(rd as *const ReaderSession);
        sess.cell_val(row, col).as_f64()
    }))
    .unwrap_or(0.0)
}

#[no_mangle]
pub unsafe extern "system" fn rxls_rd_cell_bool(rd: *mut c_void, row: u32, col: u32) -> i32 {
    ffi_guard(|| {
        if rd.is_null() {
            return Err(RxlsError::new(RXLS_ERR_INVALID_ARG, "Null reader handle"));
        }
        let sess = &*(rd as *const ReaderSession);
        Ok(if sess.cell_val(row, col).as_bool() { 1 } else { 0 })
    })
}

// ============================================================================
// High-Speed Bridges: Excel <-> SQLite & Excel <-> DBF
// ============================================================================

#[no_mangle]
pub unsafe extern "system" fn rxls_import_to_sqlite(
    xls_path: *const c_char,
    sheet_idx: i32,
    db_path: *const c_char,
    table_name: *const c_char,
    has_header: i32,
    drop_existing: i32,
) -> i32 {
    ffi_guard(|| {
        let xp = decode_c_str(xls_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty spreadsheet path"))?;
        let dp = decode_c_str(db_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty SQLite DB path"))?;
        let tn = decode_c_str(table_name)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty SQLite table name"))?;
        import_sheet_to_sqlite(
            &PathBuf::from(xp),
            sheet_idx,
            &PathBuf::from(dp),
            &tn,
            has_header != 0,
            drop_existing != 0,
        )
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_export_sqlite_to_xlsx(
    db_path: *const c_char,
    sql_or_table: *const c_char,
    xlsx_path: *const c_char,
    sheet_name: *const c_char,
) -> i32 {
    ffi_guard(|| {
        let dp = decode_c_str(db_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty SQLite DB path"))?;
        let sq = decode_c_str(sql_or_table)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty SQLite query/table"))?;
        let xp = decode_c_str(xlsx_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty output XLSX path"))?;
        let sn = decode_c_str(sheet_name);
        export_sqlite_to_xlsx(&PathBuf::from(dp), &sq, &PathBuf::from(xp), sn.as_deref())
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_import_to_dbf(
    xls_path: *const c_char,
    sheet_idx: i32,
    dbf_path: *const c_char,
    has_header: i32,
) -> i32 {
    ffi_guard(|| {
        let xp = decode_c_str(xls_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty spreadsheet path"))?;
        let dp = decode_c_str(dbf_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty output DBF path"))?;
        import_sheet_to_dbf(&PathBuf::from(xp), sheet_idx, &PathBuf::from(dp), has_header != 0)
    })
}

#[no_mangle]
pub unsafe extern "system" fn rxls_export_dbf_to_xlsx(
    dbf_path: *const c_char,
    xlsx_path: *const c_char,
    sheet_name: *const c_char,
    skip_deleted: i32,
) -> i32 {
    ffi_guard(|| {
        let dp = decode_c_str(dbf_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty input DBF path"))?;
        let xp = decode_c_str(xlsx_path)
            .filter(|s| !s.trim().is_empty())
            .ok_or_else(|| RxlsError::new(RXLS_ERR_INVALID_ARG, "Empty output XLSX path"))?;
        let sn = decode_c_str(sheet_name);
        export_dbf_to_xlsx(
            &PathBuf::from(dp),
            &PathBuf::from(xp),
            sn.as_deref(),
            skip_deleted != 0,
        )
    })
}

// ============================================================================
// Tests (Executed in GitHub Actions on both 32-bit x86 and 64-bit x64)
// ============================================================================

#[cfg(test)]
mod tests {
    use super::*;
    use crate::reader::{RXLS_CELL_BOOL, RXLS_CELL_DATETIME, RXLS_CELL_NUMBER, RXLS_CELL_STRING};

    #[test]
    fn roundtrip_write_read_sqlite_and_dbf() {
        let tmp = std::env::temp_dir().join(format!("rxls_test_{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&tmp);
        std::fs::create_dir_all(&tmp).unwrap();

        let xlsx1 = tmp.join("ventas.xlsx");
        let db_file = tmp.join("ventas.sqlite");
        let xlsx_from_sql = tmp.join("from_sqlite.xlsx");
        let dbf_file = tmp.join("ventas.dbf");
        let xlsx_from_dbf = tmp.join("from_dbf.xlsx");

        // 1. Write multi-sheet styled workbook
        let mut wb = WriterSession::new(false);
        wb.set_properties(
            Some("Informe Ventas"),
            Some("Rxls"),
            Some("Test"),
            Some("FiveWin OpenSource"),
            None,
        );
        let s0 = wb.add_sheet(Some("Facturas")).unwrap();
        let s1 = wb.add_sheet(Some("Resumen")).unwrap();
        assert_eq!(wb.sheet_count(), 2);

        let hdr_fmt = wb.create_format();
        {
            let f = wb.get_format_mut(hdr_fmt).unwrap();
            apply_font(f, Some("Calibri"), 11.0, 1, 0, 0);
            apply_colors(f, 0xFFFFFF, 0x2E5B88);
            apply_align(f, 2, 2, 0, 0);
            apply_borders(f, 1, 1, 1, 1, 0x000000);
        }

        wb.write_string(s0, 0, 0, "CODIGO", hdr_fmt).unwrap();
        wb.write_string(s0, 0, 1, "CLIENTE", hdr_fmt).unwrap();
        wb.write_string(s0, 0, 2, "IMPORTE", hdr_fmt).unwrap();
        wb.write_string(s0, 0, 3, "PAGADO", hdr_fmt).unwrap();
        wb.write_string(s0, 0, 4, "FECHA", hdr_fmt).unwrap();
        wb.write_string(s0, 0, 5, "NOTAS", hdr_fmt).unwrap();

        let long_memo = "Observaciones extensas con eñes (ñ/Ñ) y acentos (áéíóú): ".repeat(7);
        assert!(long_memo.len() > 300);

        wb.write_string(s0, 1, 0, "FAC-001", -1).unwrap();
        wb.write_string(s0, 1, 1, "Bodegas Río Duero S.L.", -1).unwrap();
        wb.write_number(s0, 1, 2, 1450.75, -1).unwrap();
        wb.write_boolean(s0, 1, 3, true, -1).unwrap();
        wb.write_date(s0, 1, 4, 2026, 12, 9, -1).unwrap();
        wb.write_string(s0, 1, 5, &long_memo, -1).unwrap();

        wb.write_string(s0, 2, 0, "FAC-002", -1).unwrap();
        wb.write_string(s0, 2, 1, "Talleres Coruña S.A.", -1).unwrap();
        wb.write_number(s0, 2, 2, 820.50, -1).unwrap();
        wb.write_boolean(s0, 2, 3, false, -1).unwrap();
        wb.write_date(s0, 2, 4, 2026, 11, 20, -1).unwrap();
        wb.write_string(s0, 2, 5, "Nota breve", -1).unwrap();

        wb.autofit(s0).unwrap();

        wb.merge_range(s1, 0, 0, 0, 1, "Total Facturado", hdr_fmt).unwrap();
        wb.write_formula(s1, 1, 0, "=SUM(Facturas!C2:C3)", -1).unwrap();

        wb.save(&xlsx1).unwrap();
        assert!(xlsx1.exists());

        // 2. Read back with ReaderSession (calamine)
        let mut rd = ReaderSession::open(&xlsx1).unwrap();
        assert_eq!(rd.sheet_count(), 2);
        assert_eq!(rd.sheet_name(0).unwrap(), "Facturas");
        assert_eq!(rd.sheet_name(1).unwrap(), "Resumen");
        assert_eq!(rd.dimensions(), (3, 6));
        assert_eq!(rd.cell_val(1, 0).cell_type(), RXLS_CELL_STRING);
        assert_eq!(rd.cell_val(1, 1).as_string(), "Bodegas Río Duero S.L.");
        assert_eq!(rd.cell_val(1, 2).cell_type(), RXLS_CELL_NUMBER);
        assert!((rd.cell_val(1, 2).as_f64() - 1450.75).abs() < 1e-6);
        assert_eq!(rd.cell_val(1, 3).cell_type(), RXLS_CELL_BOOL);
        assert!(rd.cell_val(1, 3).as_bool());
        assert_eq!(rd.cell_val(1, 4).cell_type(), RXLS_CELL_DATETIME);
        assert_eq!(rd.cell_val(1, 4).as_string(), "2026-12-09");
        rd.select_sheet_by_name("Resumen").unwrap();
        assert_eq!(rd.cell_val(0, 0).as_string(), "Total Facturado");

        // 3. Import XLSX -> SQLite & Export SQLite -> XLSX
        let n_sql = import_sheet_to_sqlite(&xlsx1, 0, &db_file, "facturas", true, true).unwrap();
        assert_eq!(n_sql, 2);
        let n_exp = export_sqlite_to_xlsx(
            &db_file,
            "SELECT CODIGO, CLIENTE, IMPORTE FROM facturas WHERE IMPORTE > 1000",
            &xlsx_from_sql,
            Some("Filtradas"),
        )
        .unwrap();
        assert_eq!(n_exp, 1);
        let rd_sql = ReaderSession::open(&xlsx_from_sql).unwrap();
        assert_eq!(rd_sql.dimensions(), (2, 3));
        assert_eq!(rd_sql.cell_val(1, 0).as_string(), "FAC-001");

        // 4. Import XLSX -> DBF (+ .fpt Memo!) & Export DBF -> XLSX
        let n_dbf = import_sheet_to_dbf(&xlsx1, 0, &dbf_file, true).unwrap();
        assert_eq!(n_dbf, 2);
        assert!(dbf_file.exists());
        assert!(dbf_file.with_extension("fpt").exists());

        let n_dbf_exp = export_dbf_to_xlsx(&dbf_file, &xlsx_from_dbf, Some("DesdeDBF"), true).unwrap();
        assert_eq!(n_dbf_exp, 2);
        let rd_dbf = ReaderSession::open(&xlsx_from_dbf).unwrap();
        assert_eq!(rd_dbf.dimensions(), (3, 6));
        assert_eq!(rd_dbf.cell_val(1, 1).as_string(), "Bodegas Río Duero S.L.");
        assert!((rd_dbf.cell_val(1, 2).as_f64() - 1450.75).abs() < 1e-6);
        assert!(rd_dbf.cell_val(1, 3).as_bool());
        assert_eq!(rd_dbf.cell_val(1, 4).as_string(), "2026-12-09");
        assert_eq!(rd_dbf.cell_val(1, 5).as_string(), long_memo);

        let _ = std::fs::remove_dir_all(&tmp);
    }
}
