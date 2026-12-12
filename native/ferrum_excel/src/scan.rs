mod xlsx;

use std::collections::HashMap;
use std::path::Path;
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};

use crate::abi::FerrumCell;
use crate::{CELL_BOOL, CELL_FLOAT, CELL_INT, CELL_NULL, CELL_STRING};

pub const ERROR_EMPTY_NAME: i32 = 1;
pub const ERROR_DUPLICATE_NAME: i32 = 2;
pub const ERROR_SHEET_NOT_FOUND: i32 = 3;
pub const ERROR_HEADER_NOT_FOUND: i32 = 4;
pub const ERROR_AMBIGUOUS_HEADER: i32 = 5;
pub const ERROR_NON_NUMERIC_FILTER: i32 = 6;
pub const ERROR_UNSUPPORTED: i32 = 7;
pub const ERROR_OVERSIZED_ROW: i32 = 8;
pub const ERROR_INVALID_SETTINGS: i32 = 9;
pub const ERROR_MALFORMED: i32 = 10;
pub const ERROR_IO: i32 = 11;
pub const ERROR_CALLBACK: i32 = 12;

const MAX_EXACT_INTEGER: f64 = 9_007_199_254_740_992.0;
const CELL_BYTES: u64 = 32;
const SENTINEL: u16 = u16::MAX;

#[derive(Debug)]
pub struct ScanError {
    pub code: i32,
    pub message: String,
    pub row: u32,
    pub column: u32,
}

impl ScanError {
    fn new(code: i32, message: impl Into<String>) -> Self {
        Self {
            code,
            message: message.into(),
            row: 0,
            column: 0,
        }
    }

    fn at(code: i32, message: impl Into<String>, row: u32, column: u32) -> Self {
        Self {
            code,
            message: message.into(),
            row,
            column,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CellKind {
    Null,
    Boolean,
    Int64,
    Float64,
    String,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Outcome {
    Completed,
    EarlyExit,
    Cancelled,
}

#[derive(Clone, Copy, Debug, Default)]
pub struct Timings {
    pub open: Duration,
    pub scan: Duration,
    pub inflate: Duration,
    pub batch_prep: Duration,
    pub accepted_rows: u64,
    pub batches: u64,
    pub input_rows: u64,
}

#[derive(Clone, Copy, Debug)]
pub struct ScanSummary {
    pub outcome: Outcome,
    pub timings: Timings,
}

pub struct ScanOptions<'a> {
    pub sheet: &'a str,
    pub columns: &'a [&'a str],
    pub filter_column: Option<&'a str>,
    pub filter_min: i64,
    pub max_rows: u32,
    pub max_bytes: u32,
    pub cancel: Option<&'a AtomicBool>,
}

pub struct PreparedBatch<'a> {
    pub source_rows: &'a [u32],
    pub cells: &'a [FerrumCell],
    pub column_count: usize,
    pub utf8: &'a [u8],
}

impl PreparedBatch<'_> {
    pub fn cell(&self, row: usize, column: usize) -> &FerrumCell {
        &self.cells[row * self.column_count + column]
    }

    pub fn text(&self, cell: &FerrumCell) -> Result<&str, ScanError> {
        let start = cell.str_offset as usize;
        let end = start + cell.str_len as usize;
        let bytes = self.utf8.get(start..end).ok_or_else(|| {
            ScanError::new(ERROR_MALFORMED, "string offset is outside the batch buffer")
        })?;
        std::str::from_utf8(bytes)
            .map_err(|_| ScanError::new(ERROR_MALFORMED, "batch text is not UTF-8"))
    }

    pub fn kind(cell: &FerrumCell) -> CellKind {
        match cell.ty {
            CELL_BOOL => CellKind::Boolean,
            CELL_INT => CellKind::Int64,
            CELL_FLOAT => CellKind::Float64,
            CELL_STRING => CellKind::String,
            _ => CellKind::Null,
        }
    }
}

enum Held {
    Null,
    Bool(bool),
    Int(i64),
    Float(f64),
    Shared(u32),
    Owned(String),
}

struct BatchBuf {
    source_rows: Vec<u32>,
    cells: Vec<FerrumCell>,
    utf8: Vec<u8>,
    /// Offset of a shared string already copied into `utf8`, indexed by shared-string id.
    shared_at: Vec<Option<(u32, u32)>>,
    column_count: usize,
    bytes: u64,
}

impl BatchBuf {
    fn new(column_count: usize, max_rows: u32) -> Self {
        let rows = max_rows.min(65_536) as usize;
        Self {
            source_rows: Vec::with_capacity(rows),
            cells: Vec::with_capacity(rows.saturating_mul(column_count)),
            utf8: Vec::with_capacity(64 * 1024),
            shared_at: Vec::new(),
            column_count,
            bytes: 0,
        }
    }

    fn is_empty(&self) -> bool {
        self.source_rows.is_empty()
    }

    fn len(&self) -> usize {
        self.source_rows.len()
    }

    fn clear(&mut self) {
        self.source_rows.clear();
        self.cells.clear();
        // Keep utf8 and shared_at. A repeated shared string is copied once per scan.
        self.bytes = 0;
    }

    fn shared_span(&self, index: u32) -> Option<(u32, u32)> {
        self.shared_at.get(index as usize).copied().flatten()
    }

    fn remember_shared(&mut self, index: u32, start: u32, len: u32) {
        let slot = index as usize;
        if slot >= 2_000_000 {
            return;
        }
        if self.shared_at.len() <= slot {
            self.shared_at.resize(slot + 1, None);
        }
        self.shared_at[slot] = Some((start, len));
    }

    fn view(&self) -> PreparedBatch<'_> {
        PreparedBatch {
            source_rows: &self.source_rows,
            cells: &self.cells,
            column_count: self.column_count,
            utf8: &self.utf8,
        }
    }
}

/// Scans one worksheet. `on_batch` returns 0 to continue, 1 to stop, and any other
/// code to abort because the caller captured a failure.
pub fn scan_path(
    path: &Path,
    options: ScanOptions<'_>,
    mut on_batch: impl FnMut(&PreparedBatch<'_>) -> i32,
) -> Result<ScanSummary, ScanError> {
    validate(&options)?;
    if cancelled(options.cancel) {
        return Ok(ScanSummary {
            outcome: Outcome::Cancelled,
            timings: Timings::default(),
        });
    }

    let mut sheet = xlsx::Sheet::open(path, options.sheet)?;
    let mut timings = Timings {
        open: sheet.open.saturating_sub(sheet.inflate_time()),
        scan: sheet.inflate_time(),
        inflate: sheet.inflate_time(),
        ..Timings::default()
    };

    let mut header_columns: HashMap<String, Vec<u32>> = HashMap::new();
    let mut headers_ready = false;
    let mut slot_for: Vec<u16> = Vec::new();
    let mut filter_slot = SENTINEL;
    let mut filter_sheet_column = 0u32;
    let mut slots: Vec<Held> = Vec::new();
    let projected = options.columns.len();
    let mut batch = BatchBuf::new(projected, options.max_rows);
    let mut current_row: Option<u32> = None;
    let mut nonempty = false;
    let mut cells_since_cancel = 0u32;
    // One clock for the read loop. Per-cell Instant::now is QueryPerformanceCounter on
    // Windows and was a large part of the measured scan.
    let scan_started = Instant::now();

    loop {
        let record = sheet.next_cell()?;
        let Some(record) = record else {
            if !headers_ready {
                resolve_headers(&options, &header_columns)?;
            } else {
                let done = finish_row(
                    &options,
                    sheet.strings(),
                    &mut timings,
                    &mut batch,
                    &mut on_batch,
                    &slots,
                    filter_slot,
                    filter_sheet_column,
                    current_row,
                    nonempty,
                    projected,
                )?;
                if done {
                    return finish_scan(timings, scan_started, &sheet, Outcome::EarlyExit);
                }
                if cancelled(options.cancel) {
                    return finish_scan(timings, scan_started, &sheet, Outcome::Cancelled);
                }
            }
            break;
        };

        let xlsx::Cell { row, column, value } = record;
        if row == 0 {
            if let Some(name) = header_name(&value, sheet.strings())? {
                if !name.is_empty() {
                    header_columns.entry(name).or_default().push(column);
                }
            }
            continue;
        }

        if !headers_ready {
            let resolved = resolve_headers(&options, &header_columns)?;
            slot_for = resolved.map;
            filter_slot = resolved.filter_slot;
            filter_sheet_column = resolved.filter_sheet_column;
            slots = (0..resolved.slot_count).map(|_| Held::Null).collect();
            let filter_column = options.filter_column.map(|_| filter_sheet_column);
            sheet.begin_data_columns(&slot_for, SENTINEL, filter_column, options.filter_min);
            headers_ready = true;
        }

        if current_row != Some(row) {
            if current_row.is_some() {
                let done = finish_row(
                    &options,
                    sheet.strings(),
                    &mut timings,
                    &mut batch,
                    &mut on_batch,
                    &slots,
                    filter_slot,
                    filter_sheet_column,
                    current_row,
                    nonempty,
                    projected,
                )?;
                if done {
                    return finish_scan(timings, scan_started, &sheet, Outcome::EarlyExit);
                }
                if cancelled(options.cancel) {
                    return finish_scan(timings, scan_started, &sheet, Outcome::Cancelled);
                }
            } else if cancelled(options.cancel) {
                return finish_scan(timings, scan_started, &sheet, Outcome::Cancelled);
            }
            reset_slots(&mut slots);
            nonempty = false;
            current_row = Some(row);
            timings.input_rows += 1;
        }

        cells_since_cancel += 1;
        if cells_since_cancel >= 256 {
            cells_since_cancel = 0;
            if cancelled(options.cancel) {
                return finish_scan(timings, scan_started, &sheet, Outcome::Cancelled);
            }
        }

        let slot = if (column as usize) < slot_for.len() {
            slot_for[column as usize]
        } else {
            SENTINEL
        };
        let needed = slot != SENTINEL;
        let held = match value {
            xlsx::Value::Empty => Held::Null,
            xlsx::Value::Marked => {
                nonempty = true;
                continue;
            }
            xlsx::Value::Formula => {
                nonempty = true;
                if needed {
                    return Err(unsupported("formula", options.sheet, row, column));
                }
                continue;
            }
            xlsx::Value::Date => {
                nonempty = true;
                if needed {
                    return Err(unsupported("date", options.sheet, row, column));
                }
                continue;
            }
            xlsx::Value::Error => {
                nonempty = true;
                if needed {
                    return Err(unsupported("error", options.sheet, row, column));
                }
                continue;
            }
            xlsx::Value::BadNumber => {
                nonempty = true;
                if needed {
                    return Err(unsupported("number", options.sheet, row, column));
                }
                continue;
            }
            xlsx::Value::Bool(value) => Held::Bool(value),
            xlsx::Value::Int(value) => Held::Int(value),
            xlsx::Value::Float(value) => Held::Float(value),
            xlsx::Value::Shared(index) => Held::Shared(index),
            xlsx::Value::Inline(value) | xlsx::Value::Plain(value) => Held::Owned(value),
        };
        if !matches!(held, Held::Null) {
            nonempty = true;
        }
        if needed {
            slots[slot as usize] = held;
        }
    }

    if emit(&mut batch, &mut timings, &mut on_batch)? {
        return finish_scan(timings, scan_started, &sheet, Outcome::EarlyExit);
    }
    if cancelled(options.cancel) {
        return finish_scan(timings, scan_started, &sheet, Outcome::Cancelled);
    }

    finish_scan(timings, scan_started, &sheet, Outcome::Completed)
}

fn finish_scan(
    mut timings: Timings,
    scan_started: Instant,
    sheet: &xlsx::Sheet,
    outcome: Outcome,
) -> Result<ScanSummary, ScanError> {
    timings.scan += scan_started.elapsed();
    timings.inflate = sheet.inflate_time();
    Ok(ScanSummary { outcome, timings })
}

struct Resolved {
    map: Vec<u16>,
    filter_slot: u16,
    filter_sheet_column: u32,
    slot_count: usize,
}

fn resolve_headers(
    options: &ScanOptions<'_>,
    headers: &HashMap<String, Vec<u32>>,
) -> Result<Resolved, ScanError> {
    let mut seen = HashMap::<&str, ()>::new();
    let mut columns = Vec::with_capacity(options.columns.len());
    for name in options.columns {
        if name.is_empty() {
            return Err(ScanError::new(
                ERROR_EMPTY_NAME,
                "a requested column name is empty",
            ));
        }
        if seen.insert(name, ()).is_some() {
            return Err(ScanError::new(
                ERROR_DUPLICATE_NAME,
                format!("duplicate requested column '{name}'"),
            ));
        }
        columns.push(lookup(headers, name)?);
    }

    let mut filter_column = None;
    let mut filter_sheet_column = 0u32;
    let mut filter_slot = SENTINEL;
    if let Some(name) = options.filter_column {
        if name.is_empty() {
            return Err(ScanError::new(
                ERROR_EMPTY_NAME,
                "the filter column name is empty",
            ));
        }
        let column = lookup(headers, name)?;
        filter_column = Some(column);
        filter_sheet_column = column;
        if let Some(position) = columns.iter().position(|candidate| *candidate == column) {
            filter_slot = position as u16;
        }
    }

    let mut width = columns.iter().copied().max().unwrap_or(0);
    if let Some(column) = filter_column {
        width = width.max(column);
    }
    let mut map = vec![SENTINEL; width as usize + 1];
    for (index, column) in columns.iter().copied().enumerate() {
        map[column as usize] = index as u16;
    }

    let mut slot_count = columns.len();
    if let Some(column) = filter_column {
        if filter_slot == SENTINEL {
            filter_slot = slot_count as u16;
            slot_count += 1;
            map[column as usize] = filter_slot;
        }
    }

    Ok(Resolved {
        map,
        filter_slot,
        filter_sheet_column,
        slot_count,
    })
}

fn lookup(headers: &HashMap<String, Vec<u32>>, name: &str) -> Result<u32, ScanError> {
    match headers.get(name) {
        Some(columns) if columns.len() == 1 => Ok(columns[0]),
        Some(_) => Err(ScanError::new(
            ERROR_AMBIGUOUS_HEADER,
            format!("ambiguous header '{name}'"),
        )),
        None => Err(ScanError::new(
            ERROR_HEADER_NOT_FOUND,
            format!("header not found: {name}"),
        )),
    }
}

#[allow(clippy::too_many_arguments)]
fn finish_row(
    options: &ScanOptions<'_>,
    strings: &xlsx::StringTable,
    timings: &mut Timings,
    batch: &mut BatchBuf,
    on_batch: &mut impl FnMut(&PreparedBatch<'_>) -> i32,
    slots: &[Held],
    filter_slot: u16,
    filter_sheet_column: u32,
    current_row: Option<u32>,
    nonempty: bool,
    projected: usize,
) -> Result<bool, ScanError> {
    let Some(row) = current_row else {
        return Ok(false);
    };
    if !nonempty {
        return Ok(false);
    }
    let source_row = row + 1;
    if filter_slot != SENTINEL {
        let minimum = options.filter_min;
        match &slots[filter_slot as usize] {
            Held::Null => return Ok(false),
            Held::Int(value) => {
                if *value < minimum {
                    return Ok(false);
                }
            }
            Held::Float(value) => {
                if *value < minimum as f64 {
                    return Ok(false);
                }
            }
            _ => {
                return Err(ScanError::at(
                    ERROR_NON_NUMERIC_FILTER,
                    format!(
                        "non-numeric filter value at {}",
                        address(options.sheet, row, filter_sheet_column)
                    ),
                    source_row,
                    filter_sheet_column + 1,
                ));
            }
        }
    }

    let mut string_bytes = 0u64;
    for slot in slots.iter().take(projected) {
        string_bytes = string_bytes
            .checked_add(text_len(slot, strings)?)
            .ok_or_else(|| ScanError::new(ERROR_INVALID_SETTINGS, "row size overflow"))?;
    }
    let row_bytes = row_payload(projected, string_bytes)?;
    if row_bytes > u64::from(options.max_bytes) {
        return Err(ScanError::at(
            ERROR_OVERSIZED_ROW,
            format!(
                "row {source_row} is {row_bytes} bytes and exceeds the {} byte batch limit",
                options.max_bytes
            ),
            source_row,
            0,
        ));
    }

    let next_bytes = batch
        .bytes
        .checked_add(row_bytes)
        .ok_or_else(|| ScanError::new(ERROR_INVALID_SETTINGS, "batch size overflow"))?;
    let batch_is_full = !batch.is_empty()
        && (batch.len() as u32 >= options.max_rows || next_bytes > u64::from(options.max_bytes));
    if batch_is_full && emit(batch, timings, on_batch)? {
        return Ok(true);
    }

    push_row(batch, strings, source_row, &slots[..projected])?;
    batch.bytes = batch
        .bytes
        .checked_add(row_bytes)
        .ok_or_else(|| ScanError::new(ERROR_INVALID_SETTINGS, "batch size overflow"))?;
    timings.accepted_rows += 1;
    Ok(false)
}

fn emit(
    batch: &mut BatchBuf,
    timings: &mut Timings,
    on_batch: &mut impl FnMut(&PreparedBatch<'_>) -> i32,
) -> Result<bool, ScanError> {
    if batch.is_empty() {
        return Ok(false);
    }
    timings.batches += 1;
    let code = on_batch(&batch.view());
    batch.clear();
    if code == 1 {
        return Ok(true);
    }
    if code != 0 {
        return Err(ScanError::new(ERROR_CALLBACK, "callback failed"));
    }
    Ok(false)
}

fn push_row(
    batch: &mut BatchBuf,
    strings: &xlsx::StringTable,
    source_row: u32,
    slots: &[Held],
) -> Result<(), ScanError> {
    batch.source_rows.push(source_row);
    for slot in slots {
        let mut cell = FerrumCell {
            int_value: 0,
            float_value: 0.0,
            str_offset: 0,
            str_len: 0,
            ty: CELL_NULL,
            bool_value: 0,
            reserved0: 0,
            reserved1: 0,
        };
        match slot {
            Held::Null => {}
            Held::Bool(value) => {
                cell.ty = CELL_BOOL;
                cell.bool_value = u8::from(*value);
            }
            Held::Int(value) => {
                cell.ty = CELL_INT;
                cell.int_value = *value;
            }
            Held::Float(value) => {
                cell.ty = CELL_FLOAT;
                cell.float_value = *value;
            }
            Held::Shared(index) => {
                let (start, len) = if let Some(found) = batch.shared_span(*index) {
                    found
                } else {
                    let bytes = strings.get(*index)?.as_bytes();
                    let start = u32::try_from(batch.utf8.len()).map_err(|_| {
                        ScanError::new(ERROR_OVERSIZED_ROW, "batch text exceeds 4 GiB")
                    })?;
                    let len = u32::try_from(bytes.len()).map_err(|_| {
                        ScanError::new(ERROR_OVERSIZED_ROW, "a text cell exceeds 4 GiB")
                    })?;
                    batch.utf8.extend_from_slice(bytes);
                    batch.remember_shared(*index, start, len);
                    (start, len)
                };
                cell.ty = CELL_STRING;
                cell.str_offset = start;
                cell.str_len = len;
                cell.reserved0 = 1;
                cell.reserved1 = *index;
            }
            Held::Owned(text) => {
                let bytes = text.as_bytes();
                let start = u32::try_from(batch.utf8.len())
                    .map_err(|_| ScanError::new(ERROR_OVERSIZED_ROW, "batch text exceeds 4 GiB"))?;
                let len = u32::try_from(bytes.len()).map_err(|_| {
                    ScanError::new(ERROR_OVERSIZED_ROW, "a text cell exceeds 4 GiB")
                })?;
                batch.utf8.extend_from_slice(bytes);
                cell.ty = CELL_STRING;
                cell.str_offset = start;
                cell.str_len = len;
            }
        }
        batch.cells.push(cell);
    }
    Ok(())
}

fn row_payload(columns: usize, string_bytes: u64) -> Result<u64, ScanError> {
    let cells = (columns as u64)
        .checked_mul(CELL_BYTES)
        .ok_or_else(|| ScanError::new(ERROR_INVALID_SETTINGS, "row size overflow"))?;
    4u64.checked_add(cells)
        .and_then(|total| total.checked_add(string_bytes))
        .ok_or_else(|| ScanError::new(ERROR_INVALID_SETTINGS, "row size overflow"))
}

fn text_len(slot: &Held, strings: &xlsx::StringTable) -> Result<u64, ScanError> {
    match slot {
        Held::Owned(value) => Ok(value.len() as u64),
        Held::Shared(index) => Ok(strings.get(*index)?.len() as u64),
        _ => Ok(0),
    }
}

fn reset_slots(slots: &mut [Held]) {
    for slot in slots {
        *slot = Held::Null;
    }
}

fn header_name(
    value: &xlsx::Value,
    strings: &xlsx::StringTable,
) -> Result<Option<String>, ScanError> {
    match value {
        xlsx::Value::Inline(value) | xlsx::Value::Plain(value) => Ok(Some(value.clone())),
        xlsx::Value::Shared(index) => Ok(Some(strings.get(*index)?.to_owned())),
        _ => Ok(None),
    }
}

fn classify_float(value: f64) -> Option<Held> {
    if !value.is_finite() {
        return None;
    }
    if value.fract() == 0.0 && value.abs() <= MAX_EXACT_INTEGER {
        return Some(Held::Int(value as i64));
    }
    Some(Held::Float(value))
}

fn unsupported(kind: &str, sheet: &str, row: u32, column: u32) -> ScanError {
    ScanError::at(
        ERROR_UNSUPPORTED,
        format!(
            "unsupported {kind} value at {}",
            address(sheet, row, column)
        ),
        row + 1,
        column + 1,
    )
}

fn address(sheet: &str, row: u32, column: u32) -> String {
    format!("{sheet}!{}{}", column_letter(column), row + 1)
}

fn column_letter(column: u32) -> String {
    let mut value = column + 1;
    let mut bytes = Vec::new();
    while value > 0 {
        value -= 1;
        bytes.push(b'A' + (value % 26) as u8);
        value /= 26;
    }
    bytes.reverse();
    String::from_utf8(bytes).expect("column letters are ASCII")
}

fn cancelled(flag: Option<&AtomicBool>) -> bool {
    flag.is_some_and(|flag| flag.load(Ordering::Acquire))
}

fn validate(options: &ScanOptions<'_>) -> Result<(), ScanError> {
    if options.sheet.is_empty() {
        return Err(ScanError::new(
            ERROR_INVALID_SETTINGS,
            "sheet name is empty",
        ));
    }
    if options.columns.is_empty() {
        return Err(ScanError::new(
            ERROR_INVALID_SETTINGS,
            "at least one column is required",
        ));
    }
    if options.columns.len() >= usize::from(SENTINEL) {
        return Err(ScanError::new(ERROR_INVALID_SETTINGS, "too many columns"));
    }
    if options.max_rows == 0 || options.max_bytes == 0 {
        return Err(ScanError::new(
            ERROR_INVALID_SETTINGS,
            "batch row and byte limits must be positive",
        ));
    }
    let mut seen = HashMap::<&str, ()>::new();
    for name in options.columns {
        if name.is_empty() {
            return Err(ScanError::new(
                ERROR_EMPTY_NAME,
                "a requested column name is empty",
            ));
        }
        if seen.insert(name, ()).is_some() {
            return Err(ScanError::new(
                ERROR_DUPLICATE_NAME,
                format!("duplicate requested column '{name}'"),
            ));
        }
    }
    if let Some(name) = options.filter_column {
        if name.is_empty() {
            return Err(ScanError::new(
                ERROR_EMPTY_NAME,
                "the filter column name is empty",
            ));
        }
    }
    Ok(())
}

fn malformed(error: impl std::fmt::Display) -> ScanError {
    ScanError::new(ERROR_MALFORMED, format!("malformed workbook: {error}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exact_integers_stay_integers_and_fractions_do_not() {
        assert!(matches!(classify_float(42.0), Some(Held::Int(42))));
        assert!(matches!(classify_float(-7.0), Some(Held::Int(-7))));
        assert!(matches!(
            classify_float(MAX_EXACT_INTEGER),
            Some(Held::Int(_))
        ));
        assert!(matches!(classify_float(1.5), Some(Held::Float(_))));
        assert!(matches!(
            classify_float(MAX_EXACT_INTEGER + 2.0),
            Some(Held::Float(_))
        ));
        assert!(classify_float(f64::NAN).is_none());
        assert!(classify_float(f64::INFINITY).is_none());
    }

    #[test]
    fn payload_uses_checked_arithmetic() {
        assert_eq!(row_payload(1, 0).unwrap(), 36);
        assert_eq!(row_payload(3, 4).unwrap(), 4 + 96 + 4);
    }
}
