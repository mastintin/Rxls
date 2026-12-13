use std::cell::RefCell;

pub const RXLS_OK: i32 = 0;
pub const RXLS_ERR_INVALID_ARG: i32 = -1;
pub const RXLS_ERR_IO: i32 = -2;
pub const RXLS_ERR_XLSX: i32 = -3;
pub const RXLS_ERR_READER: i32 = -4;
pub const RXLS_ERR_SQLITE: i32 = -5;
pub const RXLS_ERR_OUT_OF_RANGE: i32 = -6;
pub const RXLS_ERR_INTERNAL: i32 = -99;

#[derive(Debug, Clone)]
pub struct RxlsError {
    pub code: i32,
    pub message: String,
}

impl RxlsError {
    pub fn new(code: i32, message: impl Into<String>) -> Self {
        Self {
            code,
            message: message.into(),
        }
    }
}

impl From<std::io::Error> for RxlsError {
    fn from(err: std::io::Error) -> Self {
        Self::new(RXLS_ERR_IO, format!("I/O error: {err}"))
    }
}

impl From<rust_xlsxwriter::XlsxError> for RxlsError {
    fn from(err: rust_xlsxwriter::XlsxError) -> Self {
        Self::new(RXLS_ERR_XLSX, format!("XlsxWriter error: {err}"))
    }
}

impl From<calamine::Error> for RxlsError {
    fn from(err: calamine::Error) -> Self {
        Self::new(RXLS_ERR_READER, format!("Spreadsheet reader error: {err}"))
    }
}

impl From<rusqlite::Error> for RxlsError {
    fn from(err: rusqlite::Error) -> Self {
        Self::new(RXLS_ERR_SQLITE, format!("SQLite error: {err}"))
    }
}

thread_local! {
    static LAST_ERROR: RefCell<String> = const { RefCell::new(String::new()) };
}

pub fn clear_last_error() {
    LAST_ERROR.with(|slot| slot.borrow_mut().clear());
}

pub fn set_last_error(msg: impl Into<String>) {
    let text = msg.into();
    LAST_ERROR.with(|slot| *slot.borrow_mut() = text);
}

pub fn record_error(err: RxlsError) -> i32 {
    set_last_error(err.message);
    err.code
}

pub fn get_last_error() -> String {
    LAST_ERROR.with(|slot| slot.borrow().clone())
}
