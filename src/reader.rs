use std::fs::File;
use std::io::BufReader;
use std::path::Path;

use calamine::{open_workbook_auto, Data, DataType, Range, Reader, Sheets};
use chrono::Timelike;

use crate::error::{RxlsError, RXLS_ERR_OUT_OF_RANGE, RXLS_ERR_READER};

pub const RXLS_CELL_EMPTY: i32 = 0;
pub const RXLS_CELL_STRING: i32 = 1;
pub const RXLS_CELL_NUMBER: i32 = 2;
pub const RXLS_CELL_BOOL: i32 = 3;
pub const RXLS_CELL_DATETIME: i32 = 4;
pub const RXLS_CELL_ERROR: i32 = 5;

#[derive(Debug, Clone)]
pub enum CellVal {
    Empty,
    Str(String),
    Int(i64),
    Float(f64),
    Bool(bool),
    DateTimeIso(String),
    Err(String),
}

impl CellVal {
    pub fn cell_type(&self) -> i32 {
        match self {
            CellVal::Empty => RXLS_CELL_EMPTY,
            CellVal::Str(_) => RXLS_CELL_STRING,
            CellVal::Int(_) | CellVal::Float(_) => RXLS_CELL_NUMBER,
            CellVal::Bool(_) => RXLS_CELL_BOOL,
            CellVal::DateTimeIso(_) => RXLS_CELL_DATETIME,
            CellVal::Err(_) => RXLS_CELL_ERROR,
        }
    }

    pub fn as_string(&self) -> String {
        match self {
            CellVal::Empty => String::new(),
            CellVal::Str(s) => s.clone(),
            CellVal::Int(i) => i.to_string(),
            CellVal::Float(f) => {
                if f.fract() == 0.0 && f.abs() < 1e15 {
                    format!("{:.0}", f)
                } else {
                    f.to_string()
                }
            }
            CellVal::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            CellVal::DateTimeIso(dt) => dt.clone(),
            CellVal::Err(e) => e.clone(),
        }
    }

    pub fn as_f64(&self) -> f64 {
        match self {
            CellVal::Int(i) => *i as f64,
            CellVal::Float(f) => *f,
            CellVal::Bool(b) => {
                if *b {
                    1.0
                } else {
                    0.0
                }
            }
            CellVal::Str(s) => s.trim().parse::<f64>().unwrap_or(0.0),
            _ => 0.0,
        }
    }

    pub fn as_bool(&self) -> bool {
        match self {
            CellVal::Bool(b) => *b,
            CellVal::Int(i) => *i != 0,
            CellVal::Float(f) => *f != 0.0,
            CellVal::Str(s) => matches!(
                s.trim().to_ascii_uppercase().as_str(),
                "TRUE" | ".T." | "T" | "1" | "YES" | "SI" | "SÍ"
            ),
            _ => false,
        }
    }
}

pub fn decode_calamine_cell(cell: &Data) -> CellVal {
    match cell {
        Data::Empty => CellVal::Empty,
        Data::String(s) => CellVal::Str(s.clone()),
        Data::Int(i) => CellVal::Int(*i),
        Data::Float(f) => CellVal::Float(*f),
        Data::Bool(b) => CellVal::Bool(*b),
        Data::DateTime(_) | Data::DateTimeIso(_) | Data::DurationIso(_) => {
            if let Some(ndt) = cell.as_datetime() {
                if ndt.hour() == 0 && ndt.minute() == 0 && ndt.second() == 0 && ndt.nanosecond() == 0
                {
                    CellVal::DateTimeIso(ndt.format("%Y-%m-%d").to_string())
                } else {
                    CellVal::DateTimeIso(ndt.format("%Y-%m-%d %H:%M:%S").to_string())
                }
            } else {
                CellVal::Str(cell.to_string())
            }
        }
        Data::Error(e) => CellVal::Err(format!("{e:?}")),
    }
}

pub struct ReaderSession {
    sheets: Sheets<BufReader<File>>,
    sheet_names: Vec<String>,
    active_range: Option<Range<Data>>,
    active_index: Option<usize>,
}

impl ReaderSession {
    pub fn open(path: &Path) -> Result<Self, RxlsError> {
        let sheets = open_workbook_auto(path)?;
        let sheet_names = sheets.sheet_names().to_vec();
        let mut sess = Self {
            sheets,
            sheet_names,
            active_range: None,
            active_index: None,
        };
        if !sess.sheet_names.is_empty() {
            sess.select_sheet(0)?;
        }
        Ok(sess)
    }

    pub fn sheet_count(&self) -> i32 {
        self.sheet_names.len() as i32
    }

    pub fn sheet_name(&self, idx: i32) -> Result<&str, RxlsError> {
        if idx < 0 || (idx as usize) >= self.sheet_names.len() {
            return Err(RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Sheet index {idx} out of range"),
            ));
        }
        Ok(&self.sheet_names[idx as usize])
    }

    pub fn select_sheet(&mut self, idx: i32) -> Result<(), RxlsError> {
        if idx < 0 || (idx as usize) >= self.sheet_names.len() {
            return Err(RxlsError::new(
                RXLS_ERR_OUT_OF_RANGE,
                format!("Sheet index {idx} out of range"),
            ));
        }
        let u = idx as usize;
        if self.active_index == Some(u) && self.active_range.is_some() {
            return Ok(());
        }
        let name = self.sheet_names[u].clone();
        let range = self.sheets.worksheet_range(&name)?;
        self.active_range = Some(range);
        self.active_index = Some(u);
        Ok(())
    }

    pub fn select_sheet_by_name(&mut self, target: &str) -> Result<(), RxlsError> {
        let pos = self
            .sheet_names
            .iter()
            .position(|n| n.eq_ignore_ascii_case(target.trim()))
            .ok_or_else(|| {
                RxlsError::new(
                    RXLS_ERR_READER,
                    format!("Worksheet '{}' not found", target),
                )
            })?;
        self.select_sheet(pos as i32)
    }

    pub fn dimensions(&self) -> (u32, u32) {
        match &self.active_range {
            Some(r) => {
                let (h, w) = r.get_size();
                (h as u32, w as u32)
            }
            None => (0, 0),
        }
    }

    pub fn cell_val(&self, row: u32, col: u32) -> CellVal {
        match &self.active_range {
            Some(r) => match r.get((row as usize, col as usize)) {
                Some(d) => decode_calamine_cell(d),
                None => CellVal::Empty,
            },
            None => CellVal::Empty,
        }
    }

    pub fn extract_grid(&self) -> Vec<Vec<CellVal>> {
        let Some(r) = &self.active_range else {
            return Vec::new();
        };
        r.rows()
            .map(|row| row.iter().map(decode_calamine_cell).collect())
            .collect()
    }
}
