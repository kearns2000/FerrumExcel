//! Streaming xlsx scans. The CLI and the C ABI both call [`scan_path`].
//!
//! The sheet scanner inflates the worksheet and the shared-string table, then
//! decodes only the columns the caller selected plus the filter column.

mod abi;
mod scan;

pub use abi::{
    FerrumBatchView, FerrumByteSpan, FerrumCell, FerrumErrorInfo, FerrumScanRequest, ABI_VERSION,
    CELL_BOOL, CELL_FLOAT, CELL_INT, CELL_NULL, CELL_STRING,
};
pub use scan::{
    scan_path, CellKind, Outcome, PreparedBatch, ScanError, ScanOptions, ScanSummary, Timings,
    ERROR_AMBIGUOUS_HEADER, ERROR_CALLBACK, ERROR_DUPLICATE_NAME, ERROR_EMPTY_NAME,
    ERROR_HEADER_NOT_FOUND, ERROR_INVALID_SETTINGS, ERROR_IO, ERROR_MALFORMED,
    ERROR_NON_NUMERIC_FILTER, ERROR_OVERSIZED_ROW, ERROR_SHEET_NOT_FOUND, ERROR_UNSUPPORTED,
};
