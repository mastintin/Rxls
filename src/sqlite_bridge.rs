use std::collections::HashSet;
use std::path::Path;

use rusqlite::types::{Value, ValueRef};
use rusqlite::{params_from_iter, Connection};
use rust_xlsxwriter::{Format, FormatAlign, FormatBorder};

use crate::error::{RxlsError, RXLS_ERR_INVALID_ARG};
use crate::reader::{CellVal, ReaderSession};
use crate::writer::{apply_borders, apply_colors, apply_font, WriterSession};

#[derive(Clone, Copy, PartialEq, Eq)]
enum SqlAffinity {
    Unknown,
    Integer,
    Real,
    Text,
}

impl SqlAffinity {
    fn observe(self, val: &CellVal) -> Self {
        match val {
            CellVal::Empty => self,
            CellVal::Int(_) | CellVal::Bool(_) => match self {
                SqlAffinity::Unknown | SqlAffinity::Integer => SqlAffinity::Integer,
                SqlAffinity::Real => SqlAffinity::Real,
                SqlAffinity::Text => SqlAffinity::Text,
            },
            CellVal::Float(_) => match self {
                SqlAffinity::Unknown | SqlAffinity::Integer | SqlAffinity::Real => {
                    SqlAffinity::Real
                }
                SqlAffinity::Text => SqlAffinity::Text,
            },
            CellVal::Str(_) | CellVal::DateTimeIso(_) | CellVal::Err(_) => SqlAffinity::Text,
        }
    }

    fn sql_type(self) -> &'static str {
        match self {
            SqlAffinity::Integer => "INTEGER",
            SqlAffinity::Real => "REAL",
            SqlAffinity::Unknown | SqlAffinity::Text => "TEXT",
        }
    }
}

fn esc_ident(ident: &str) -> String {
    ident.replace('"', "\"\"")
}

fn sanitize_col_names(raw_headers: &[CellVal], ncols: usize, has_header: bool) -> Vec<String> {
    let mut used = HashSet::new();
    let mut out = Vec::with_capacity(ncols);
    for idx in 0..ncols {
        let base = if has_header {
            let candidate = raw_headers
                .get(idx)
                .map(|c| c.as_string().trim().to_string())
                .unwrap_or_default();
            if candidate.is_empty() {
                format!("col_{}", idx + 1)
            } else {
                candidate
            }
        } else {
            format!("col_{}", idx + 1)
        };

        let mut name = base.clone();
        let mut suffix = 2usize;
        while !used.insert(name.to_ascii_lowercase()) {
            name = format!("{base}_{suffix}");
            suffix += 1;
        }
        out.push(name);
    }
    out
}

pub fn import_sheet_to_sqlite(
    xls_path: &Path,
    sheet_idx: i32,
    db_path: &Path,
    table_name: &str,
    has_header: bool,
    drop_existing: bool,
) -> Result<i32, RxlsError> {
    let tbl = table_name.trim();
    if tbl.is_empty() {
        return Err(RxlsError::new(
            RXLS_ERR_INVALID_ARG,
            "SQLite table_name cannot be empty",
        ));
    }

    let mut reader = ReaderSession::open(xls_path)?;
    if sheet_idx >= 0 {
        reader.select_sheet(sheet_idx)?;
    }
    let grid = reader.extract_grid();
    let ncols = grid.iter().map(|r| r.len()).max().unwrap_or(0);
    if grid.is_empty() || ncols == 0 {
        return Ok(0);
    }

    let col_names = sanitize_col_names(&grid[0], ncols, has_header);
    let start_row = if has_header { 1 } else { 0 };
    let data_rows = if start_row < grid.len() {
        &grid[start_row..]
    } else {
        &[]
    };

    let mut affinities = vec![SqlAffinity::Unknown; ncols];
    for row in data_rows {
        for (c, aff) in affinities.iter_mut().enumerate() {
            if let Some(val) = row.get(c) {
                *aff = aff.observe(val);
            }
        }
    }

    let mut conn = Connection::open(db_path)?;
    let tx = conn.transaction()?;

    let esc_tbl = esc_ident(tbl);
    if drop_existing {
        tx.execute(&format!("DROP TABLE IF EXISTS \"{esc_tbl}\""), [])?;
    }

    let cols_ddl: Vec<String> = col_names
        .iter()
        .zip(affinities.iter())
        .map(|(n, a)| format!("\"{}\" {}", esc_ident(n), a.sql_type()))
        .collect();
    let create_sql = format!(
        "CREATE TABLE IF NOT EXISTS \"{esc_tbl}\" ({})",
        cols_ddl.join(", ")
    );
    tx.execute(&create_sql, [])?;

    let quoted_cols: Vec<String> = col_names
        .iter()
        .map(|n| format!("\"{}\"", esc_ident(n)))
        .collect();
    let placeholders: Vec<String> = (1..=ncols).map(|i| format!("?{i}")).collect();
    let insert_sql = format!(
        "INSERT INTO \"{esc_tbl}\" ({}) VALUES ({})",
        quoted_cols.join(", "),
        placeholders.join(", ")
    );

    let mut imported = 0i32;
    {
        let mut stmt = tx.prepare(&insert_sql)?;
        let mut params = Vec::with_capacity(ncols);
        for row in data_rows {
            if row.iter().all(|c| matches!(c, CellVal::Empty)) {
                continue;
            }
            params.clear();
            for c in 0..ncols {
                let cell = row.get(c).unwrap_or(&CellVal::Empty);
                let sql_val = match cell {
                    CellVal::Empty => Value::Null,
                    CellVal::Int(i) => Value::Integer(*i),
                    CellVal::Float(f) => Value::Real(*f),
                    CellVal::Bool(b) => Value::Integer(if *b { 1 } else { 0 }),
                    CellVal::Str(s) => Value::Text(s.clone()),
                    CellVal::DateTimeIso(dt) => Value::Text(dt.clone()),
                    CellVal::Err(e) => Value::Text(e.clone()),
                };
                params.push(sql_val);
            }
            stmt.execute(params_from_iter(params.iter()))?;
            imported += 1;
        }
    }

    tx.commit()?;
    Ok(imported)
}

pub fn export_sqlite_to_xlsx(
    db_path: &Path,
    sql_or_table: &str,
    xlsx_path: &Path,
    sheet_name: Option<&str>,
) -> Result<i32, RxlsError> {
    let trimmed = sql_or_table.trim();
    if trimmed.is_empty() {
        return Err(RxlsError::new(
            RXLS_ERR_INVALID_ARG,
            "SQL query or table name cannot be empty",
        ));
    }

    let upper = trimmed.to_ascii_uppercase();
    let sql = if upper.starts_with("SELECT ")
        || upper.starts_with("SELECT\t")
        || upper.starts_with("SELECT\n")
        || upper.starts_with("WITH ")
        || upper.starts_with("PRAGMA ")
    {
        trimmed.to_string()
    } else {
        format!("SELECT * FROM \"{}\"", esc_ident(trimmed))
    };

    let conn = Connection::open(db_path)?;
    let mut stmt = conn.prepare(&sql)?;
    let col_names: Vec<String> = stmt.column_names().into_iter().map(String::from).collect();
    let ncols = col_names.len();
    if ncols == 0 {
        return Ok(0);
    }

    let mut writer = WriterSession::new(false);
    let s_idx = writer.add_sheet(sheet_name)?;

    // Header format: Navy background (#1F4E78), White bold text, thin borders
    let hdr_fmt = writer.create_format();
    if let Ok(f) = writer.get_format_mut(hdr_fmt) {
        apply_font(f, None, 11.0, 1, 0, 0);
        apply_colors(f, 0xFFFFFF, 0x1F4E78);
        *f = f.clone().set_align(FormatAlign::Center);
        apply_borders(
            f,
            FormatBorder::Thin as i32,
            FormatBorder::Thin as i32,
            FormatBorder::Thin as i32,
            FormatBorder::Thin as i32,
            -1,
        );
    }

    for (c, col_title) in col_names.iter().enumerate() {
        writer.write_string(s_idx, 0, c as u16, col_title, hdr_fmt)?;
    }

    let dec_fmt = writer.create_format();
    if let Ok(f) = writer.get_format_mut(dec_fmt) {
        *f = Format::new().set_num_format("#,##0.00");
    }

    let mut rows = stmt.query([])?;
    let mut row_idx = 1u32;
    while let Some(row) = rows.next()? {
        for c in 0..ncols {
            match row.get_ref(c)? {
                ValueRef::Null => {}
                ValueRef::Integer(i) => {
                    writer.write_number(s_idx, row_idx, c as u16, i as f64, -1)?;
                }
                ValueRef::Real(f) => {
                    writer.write_number(s_idx, row_idx, c as u16, f, dec_fmt)?;
                }
                ValueRef::Text(bytes) => {
                    let text = String::from_utf8_lossy(bytes);
                    writer.write_string(s_idx, row_idx, c as u16, &text, -1)?;
                }
                ValueRef::Blob(blob) => {
                    let hex_preview = format!("<BLOB {} bytes>", blob.len());
                    writer.write_string(s_idx, row_idx, c as u16, &hex_preview, -1)?;
                }
            }
        }
        row_idx += 1;
    }

    let exported = (row_idx - 1) as i32;
    writer.freeze_panes(s_idx, 1, 0)?;
    if exported > 0 && ncols > 0 {
        writer.autofilter(s_idx, 0, 0, row_idx - 1, (ncols - 1) as u16)?;
    }
    writer.autofit(s_idx)?;
    writer.save(xlsx_path)?;

    Ok(exported)
}
