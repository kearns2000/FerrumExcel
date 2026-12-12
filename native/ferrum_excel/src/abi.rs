use std::ffi::c_void;
use std::mem::{align_of, offset_of, size_of};
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::Path;
use std::ptr;
use std::sync::atomic::AtomicBool;

use crate::scan::{
    scan_path, Outcome, ScanError, ScanOptions, ERROR_CALLBACK, ERROR_INVALID_SETTINGS,
};

pub const ABI_VERSION: u32 = 1;
pub const CELL_NULL: u8 = 0;
pub const CELL_BOOL: u8 = 1;
pub const CELL_INT: u8 = 2;
pub const CELL_FLOAT: u8 = 3;
pub const CELL_STRING: u8 = 4;

pub const STATUS_OK: i32 = 0;
pub const STATUS_EARLY_EXIT: i32 = 1;
pub const STATUS_CANCELLED: i32 = 2;
pub const STATUS_CALLBACK_EXCEPTION: i32 = 3;
pub const STATUS_ERROR: i32 = 4;
pub const STATUS_PANIC: i32 = 5;
pub const STATUS_ABI_MISMATCH: i32 = 6;

#[repr(C)]
#[derive(Clone, Copy)]
pub struct FerrumCell {
    pub int_value: i64,
    pub float_value: f64,
    pub str_offset: u32,
    pub str_len: u32,
    pub ty: u8,
    pub bool_value: u8,
    pub reserved0: u16,
    pub reserved1: u32,
}

#[repr(C)]
pub struct FerrumBatchView {
    pub row_count: u32,
    pub column_count: u32,
    pub source_rows: *const u32,
    pub cells: *const FerrumCell,
    pub utf8: *const u8,
    pub utf8_len: u32,
    pub reserved: u32,
}

#[repr(C)]
#[derive(Clone, Copy)]
pub struct FerrumByteSpan {
    pub ptr: *const u8,
    pub len: u64,
}

#[repr(C)]
pub struct FerrumErrorInfo {
    pub code: i32,
    pub row: u32,
    pub column: u32,
    pub message_len: u32,
}

#[repr(C)]
pub struct FerrumScanRequest {
    pub abi_version: u32,
    pub struct_size: u32,
    pub max_rows: u32,
    pub max_bytes: u32,
    pub has_filter: u32,
    pub reserved0: u32,
    pub path_ptr: *const u8,
    pub path_len: u64,
    pub sheet_ptr: *const u8,
    pub sheet_len: u64,
    pub columns_ptr: *const FerrumByteSpan,
    pub column_count: u64,
    pub filter_ptr: *const u8,
    pub filter_len: u64,
    pub filter_min: i64,
    pub callback: Option<extern "C" fn(*const FerrumBatchView, *mut c_void) -> i32>,
    pub user_data: *mut c_void,
    pub cancel: *mut FerrumCancel,
}

#[repr(C)]
pub struct FerrumAbiLayout {
    pub abi_version: u32,
    pub cell_size: u32,
    pub cell_align: u32,
    pub cell_off_int: u32,
    pub cell_off_float: u32,
    pub cell_off_str_off: u32,
    pub cell_off_str_len: u32,
    pub cell_off_ty: u32,
    pub cell_off_bool: u32,
    pub batch_size: u32,
    pub batch_off_source_rows: u32,
    pub batch_off_cells: u32,
    pub batch_off_utf8: u32,
    pub batch_off_utf8_len: u32,
    pub request_size: u32,
    pub error_size: u32,
    pub span_size: u32,
    pub pointer_size: u32,
}

pub struct FerrumCancel {
    flag: AtomicBool,
}

#[no_mangle]
pub extern "C" fn ferrum_excel_abi_version() -> u32 {
    ABI_VERSION
}

#[no_mangle]
pub extern "C" fn ferrum_excel_abi_layout(out: *mut FerrumAbiLayout) {
    if out.is_null() {
        return;
    }
    unsafe {
        *out = current_layout();
    }
}

#[no_mangle]
pub extern "C" fn ferrum_excel_cancel_create() -> *mut FerrumCancel {
    Box::into_raw(Box::new(FerrumCancel {
        flag: AtomicBool::new(false),
    }))
}

#[no_mangle]
pub extern "C" fn ferrum_excel_cancel_signal(cancel: *mut FerrumCancel) {
    if !cancel.is_null() {
        unsafe {
            (*cancel)
                .flag
                .store(true, std::sync::atomic::Ordering::Release)
        };
    }
}

#[no_mangle]
pub extern "C" fn ferrum_excel_cancel_destroy(cancel: *mut FerrumCancel) {
    if !cancel.is_null() {
        unsafe { drop(Box::from_raw(cancel)) };
    }
}

#[no_mangle]
pub extern "C" fn ferrum_excel_scan(
    request: *const FerrumScanRequest,
    err_buf: *mut u8,
    err_buf_len: usize,
    err_info: *mut FerrumErrorInfo,
) -> i32 {
    let result = catch_unwind(AssertUnwindSafe(|| {
        scan_request(request, err_buf, err_buf_len, err_info)
    }));
    match result {
        Ok(code) => code,
        Err(_) => {
            write_message(
                err_buf,
                err_buf_len,
                err_info,
                &ScanError {
                    code: STATUS_PANIC,
                    message: "native scan panicked".to_owned(),
                    row: 0,
                    column: 0,
                },
            );
            STATUS_PANIC
        }
    }
}

fn scan_request(
    request: *const FerrumScanRequest,
    err_buf: *mut u8,
    err_buf_len: usize,
    err_info: *mut FerrumErrorInfo,
) -> i32 {
    if request.is_null() {
        return fail(
            err_buf,
            err_buf_len,
            err_info,
            ScanError {
                code: ERROR_INVALID_SETTINGS,
                message: "scan request is null".to_owned(),
                row: 0,
                column: 0,
            },
        );
    }
    let request = unsafe { &*request };
    if request.abi_version != ABI_VERSION
        || request.struct_size != size_of::<FerrumScanRequest>() as u32
    {
        return STATUS_ABI_MISMATCH;
    }
    let Some(callback) = request.callback else {
        return fail(
            err_buf,
            err_buf_len,
            err_info,
            ScanError {
                code: ERROR_INVALID_SETTINGS,
                message: "scan callback is null".to_owned(),
                row: 0,
                column: 0,
            },
        );
    };

    let parsed = match parse_request(request) {
        Ok(value) => value,
        Err(error) => return fail(err_buf, err_buf_len, err_info, error),
    };
    let path = parsed.path;
    let sheet = parsed.sheet;
    let columns = parsed.columns;
    let filter_column = parsed.filter_column;
    let cancel_ref = parsed.cancel;
    let column_refs: Vec<&str> = columns.iter().map(String::as_str).collect();
    let options = ScanOptions {
        sheet: &sheet,
        columns: &column_refs,
        filter_column: filter_column.as_deref(),
        filter_min: request.filter_min,
        max_rows: request.max_rows,
        max_bytes: request.max_bytes,
        cancel: cancel_ref,
    };
    let user = request.user_data;
    let summary = match scan_path(Path::new(&path), options, |batch| {
        let view = FerrumBatchView {
            row_count: batch.source_rows.len() as u32,
            column_count: batch.column_count as u32,
            source_rows: batch.source_rows.as_ptr(),
            cells: batch.cells.as_ptr(),
            utf8: batch.utf8.as_ptr(),
            utf8_len: batch.utf8.len() as u32,
            reserved: 0,
        };
        callback(&view, user)
    }) {
        Ok(summary) => summary,
        Err(error) => {
            let status = if error.code == ERROR_CALLBACK {
                STATUS_CALLBACK_EXCEPTION
            } else {
                STATUS_ERROR
            };
            write_message(err_buf, err_buf_len, err_info, &error);
            return status;
        }
    };
    match summary.outcome {
        Outcome::Completed => STATUS_OK,
        Outcome::EarlyExit => STATUS_EARLY_EXIT,
        Outcome::Cancelled => STATUS_CANCELLED,
    }
}

struct ParsedRequest<'a> {
    path: String,
    sheet: String,
    columns: Vec<String>,
    filter_column: Option<String>,
    cancel: Option<&'a AtomicBool>,
}

fn parse_request(request: &FerrumScanRequest) -> Result<ParsedRequest<'_>, ScanError> {
    let path = read_utf8(request.path_ptr, request.path_len, "path")?;
    let sheet = read_utf8(request.sheet_ptr, request.sheet_len, "sheet")?;
    if request.column_count > 16_384 {
        return Err(ScanError {
            code: ERROR_INVALID_SETTINGS,
            message: "too many columns".to_owned(),
            row: 0,
            column: 0,
        });
    }
    if request.columns_ptr.is_null() {
        return Err(ScanError {
            code: ERROR_INVALID_SETTINGS,
            message: "column list is null".to_owned(),
            row: 0,
            column: 0,
        });
    }
    let spans =
        unsafe { std::slice::from_raw_parts(request.columns_ptr, request.column_count as usize) };
    let mut columns = Vec::with_capacity(spans.len());
    for span in spans {
        columns.push(read_utf8(span.ptr, span.len, "column")?);
    }
    let filter_column = if request.has_filter == 0 {
        None
    } else {
        Some(read_utf8(
            request.filter_ptr,
            request.filter_len,
            "filter column",
        )?)
    };
    let cancel = if request.cancel.is_null() {
        None
    } else {
        Some(unsafe { &(*request.cancel).flag })
    };
    Ok(ParsedRequest {
        path,
        sheet,
        columns,
        filter_column,
        cancel,
    })
}

fn read_utf8(ptr: *const u8, len: u64, what: &str) -> Result<String, ScanError> {
    if len > 1_048_576 {
        return Err(ScanError {
            code: ERROR_INVALID_SETTINGS,
            message: format!("{what} is too long"),
            row: 0,
            column: 0,
        });
    }
    if len == 0 {
        return Ok(String::new());
    }
    if ptr.is_null() {
        return Err(ScanError {
            code: ERROR_INVALID_SETTINGS,
            message: format!("{what} pointer is null"),
            row: 0,
            column: 0,
        });
    }
    let bytes = unsafe { std::slice::from_raw_parts(ptr, len as usize) };
    let text = std::str::from_utf8(bytes).map_err(|_| ScanError {
        code: ERROR_INVALID_SETTINGS,
        message: format!("{what} is not UTF-8"),
        row: 0,
        column: 0,
    })?;
    Ok(text.to_owned())
}

fn fail(
    err_buf: *mut u8,
    err_buf_len: usize,
    err_info: *mut FerrumErrorInfo,
    error: ScanError,
) -> i32 {
    write_message(err_buf, err_buf_len, err_info, &error);
    STATUS_ERROR
}

fn write_message(
    err_buf: *mut u8,
    err_buf_len: usize,
    err_info: *mut FerrumErrorInfo,
    error: &ScanError,
) {
    if err_info.is_null() {
        return;
    }
    let bytes = error.message.as_bytes();
    let len = bytes.len().min(err_buf_len);
    if !err_buf.is_null() && len > 0 {
        unsafe { ptr::copy_nonoverlapping(bytes.as_ptr(), err_buf, len) };
    }
    unsafe {
        *err_info = FerrumErrorInfo {
            code: error.code,
            row: error.row,
            column: error.column,
            message_len: len as u32,
        };
    }
}

fn current_layout() -> FerrumAbiLayout {
    FerrumAbiLayout {
        abi_version: ABI_VERSION,
        cell_size: size_of::<FerrumCell>() as u32,
        cell_align: align_of::<FerrumCell>() as u32,
        cell_off_int: offset_of!(FerrumCell, int_value) as u32,
        cell_off_float: offset_of!(FerrumCell, float_value) as u32,
        cell_off_str_off: offset_of!(FerrumCell, str_offset) as u32,
        cell_off_str_len: offset_of!(FerrumCell, str_len) as u32,
        cell_off_ty: offset_of!(FerrumCell, ty) as u32,
        cell_off_bool: offset_of!(FerrumCell, bool_value) as u32,
        batch_size: size_of::<FerrumBatchView>() as u32,
        batch_off_source_rows: offset_of!(FerrumBatchView, source_rows) as u32,
        batch_off_cells: offset_of!(FerrumBatchView, cells) as u32,
        batch_off_utf8: offset_of!(FerrumBatchView, utf8) as u32,
        batch_off_utf8_len: offset_of!(FerrumBatchView, utf8_len) as u32,
        request_size: size_of::<FerrumScanRequest>() as u32,
        error_size: size_of::<FerrumErrorInfo>() as u32,
        span_size: size_of::<FerrumByteSpan>() as u32,
        pointer_size: size_of::<usize>() as u32,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn abi_layout_matches_the_header() {
        let layout = current_layout();
        assert_eq!(layout.pointer_size, 8);
        assert_eq!(layout.cell_size, 32);
        assert_eq!(layout.cell_align, 8);
        assert_eq!(layout.cell_off_int, 0);
        assert_eq!(layout.cell_off_float, 8);
        assert_eq!(layout.cell_off_str_off, 16);
        assert_eq!(layout.cell_off_str_len, 20);
        assert_eq!(layout.cell_off_ty, 24);
        assert_eq!(layout.cell_off_bool, 25);
        assert_eq!(layout.batch_size, 40);
        assert_eq!(layout.batch_off_source_rows, 8);
        assert_eq!(layout.batch_off_cells, 16);
        assert_eq!(layout.batch_off_utf8, 24);
        assert_eq!(layout.batch_off_utf8_len, 32);
        assert_eq!(layout.request_size, 120);
        assert_eq!(layout.error_size, 16);
        assert_eq!(layout.span_size, 16);
    }
}
