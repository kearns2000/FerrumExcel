//! Column-selective `.xlsx` reader.
//!
//! The shared-string table and styles load during open. The worksheet inflates
//! while the scan walks cell markup. Only the output columns and the filter
//! column are fully decoded; other cells are skipped or checked for emptiness.

use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::sync::mpsc::{self, Receiver, Sender};
use std::thread::JoinHandle;
use std::time::{Duration, Instant};

use flate2::read::DeflateDecoder;
use memchr::memmem::Finder;
use zip::result::ZipError;
use zip::{CompressionMethod, ZipArchive};

use super::{classify_float, malformed, Held, ScanError, ERROR_IO, ERROR_SHEET_NOT_FOUND};

const MAX_EXACT_INTEGER_MAGNITUDE: u64 = 1 << 53;
const INFLATE_CHUNK: usize = 256 * 1024;
/// Linux compacts less often. Copying the tail every 2 MB showed up on the large sheet.
/// Windows and macOS keep the 2 MB window.
#[cfg(target_os = "linux")]
const COMPACT_THRESHOLD: usize = 8 * 1024 * 1024;
#[cfg(not(target_os = "linux"))]
const COMPACT_THRESHOLD: usize = 2 * 1024 * 1024;
/// Streaming inflate from a length-limited file read (no full compressed Vec) plus
/// sliding-window compact. The next chunk inflates on a side thread while the scan
/// reads the current one. Set false only to A/B against one-shot inflate.
const STREAMING_INFLATE: bool = true;

pub(super) enum Value {
    Empty,
    /// A cell the caller did not decode, and the row is not empty.
    Marked,
    Formula,
    Date,
    Error,
    Bool(bool),
    Int(i64),
    Float(f64),
    BadNumber,
    Shared(u32),
    Inline(String),
    /// Untyped text that is not a number. Identifiers stay text.
    Plain(String),
}

pub(super) struct Cell {
    pub row: u32,
    pub column: u32,
    pub value: Value,
}

pub(super) struct StringTable {
    buf: Vec<u8>,
    spans: Vec<(u32, u32)>,
}

impl StringTable {
    pub(super) fn get(&self, index: u32) -> Result<&str, ScanError> {
        let (start, len) = self.spans.get(index as usize).ok_or_else(|| {
            malformed(format!("shared string index {index} is outside the table"))
        })?;
        let start = *start as usize;
        let end = start + *len as usize;
        let bytes = self
            .buf
            .get(start..end)
            .ok_or_else(|| malformed("shared string span is outside the table"))?;
        std::str::from_utf8(bytes).map_err(|_| malformed("shared string is not UTF-8"))
    }

    fn has_text(&self, index: u32) -> Result<bool, ScanError> {
        match self.spans.get(index as usize) {
            Some((_, len)) => Ok(*len > 0),
            None => Err(malformed(format!(
                "shared string index {index} is outside the table"
            ))),
        }
    }
}

enum CellMode {
    Decode,
    NonemptyOnly,
    TailSkip,
}

struct FillJob {
    ptr: *mut u8,
    len: usize,
}

// The worker only writes this tail, and only until that read returns.
unsafe impl Send for FillJob {}

/// Inflates the next chunk into the spare tail of the scan buffer while the scan
/// thread reads bytes already appended. One read is in flight.
struct Prefetch {
    jobs: Option<Sender<FillJob>>,
    replies: Receiver<std::io::Result<(usize, Duration)>>,
    handle: Option<JoinHandle<()>>,
    inflight: bool,
    start: usize,
    chunk: usize,
}

impl Prefetch {
    fn start(reader: Box<dyn Read + Send>, chunk: usize) -> Result<Self, ScanError> {
        let (tx, job_rx) = mpsc::channel();
        let (out_tx, replies) = mpsc::channel();
        let handle = std::thread::Builder::new()
            .name("ferrum-inflate".to_owned())
            .spawn(move || {
                #[cfg(target_os = "linux")]
                pin_inflate_thread();
                inflate_ahead(reader, job_rx, out_tx);
            })
            .map_err(|error| malformed(error.to_string()))?;
        Ok(Self {
            jobs: Some(tx),
            replies,
            handle: Some(handle),
            inflight: false,
            start: 0,
            chunk,
        })
    }

    fn begin(&mut self, buf: &mut Vec<u8>) -> Result<(), ScanError> {
        if self.inflight {
            return Ok(());
        }
        let Some(jobs) = &self.jobs else {
            return Ok(());
        };
        let start = buf.len();
        let chunk = self.chunk;
        if buf.capacity() < start + chunk {
            buf.reserve(chunk);
        }
        // The worker writes only this tail. The scan thread stays inside `..start`
        // and does not reallocate until `finish`.
        let ptr = unsafe { buf.as_mut_ptr().add(start) };
        jobs.send(FillJob { ptr, len: chunk })
            .map_err(|_| malformed("inflate stopped"))?;
        self.inflight = true;
        self.start = start;
        Ok(())
    }

    fn finish(&mut self, buf: &mut Vec<u8>, inflate: &mut Duration) -> Result<usize, ScanError> {
        if !self.inflight {
            return Ok(0);
        }
        self.inflight = false;
        let (n, elapsed) = self
            .replies
            .recv()
            .map_err(|_| malformed("inflate stopped"))?
            .map_err(|error| malformed(error.to_string()))?;
        *inflate += elapsed;
        if n == 0 {
            self.jobs.take();
            return Ok(0);
        }
        // `read` initialized the first `n` bytes of the tail.
        unsafe { buf.set_len(self.start + n) };
        Ok(n)
    }

    /// Waits for the in-flight chunk, appends it, and starts the next read.
    /// Returns false at end of input.
    fn pull(&mut self, buf: &mut Vec<u8>, inflate: &mut Duration) -> Result<bool, ScanError> {
        if self.jobs.is_none() && !self.inflight {
            return Ok(false);
        }
        if !self.inflight {
            self.begin(buf)?;
        }
        let n = self.finish(buf, inflate)?;
        if n == 0 {
            return Ok(false);
        }
        self.begin(buf)?;
        Ok(true)
    }
}

impl Drop for Prefetch {
    fn drop(&mut self) {
        self.jobs.take();
        if let Some(handle) = self.handle.take() {
            let _ = handle.join();
        }
    }
}

/// Run the inflate thread on a different CPU from the caller. A failed call keeps
/// the process default. This does not change the calling thread's affinity.
#[cfg(target_os = "linux")]
fn pin_inflate_thread() {
    const CPU_SETSIZE: usize = 1024;
    let ncpu = match std::thread::available_parallelism() {
        Ok(count) => count.get(),
        Err(_) => return,
    };
    if ncpu <= 1 || ncpu > CPU_SETSIZE {
        return;
    }
    let current = unsafe { sched_getcpu() };
    if current < 0 {
        return;
    }
    let target = (current as usize + 1) % ncpu;
    let mut bits = [0usize; CPU_SETSIZE / usize::BITS as usize];
    let word = target / usize::BITS as usize;
    let offset = target % usize::BITS as usize;
    bits[word] |= 1usize << offset;
    unsafe {
        let _ = sched_setaffinity(0, std::mem::size_of_val(&bits), bits.as_ptr().cast());
    }
}

#[cfg(target_os = "linux")]
unsafe extern "C" {
    fn sched_getcpu() -> i32;
    fn sched_setaffinity(pid: i32, cpusetsize: usize, mask: *const u8) -> i32;
}

/// 256 KB chunks are faster on the 100k sheet. A sheet of at least 256 MB
/// uncompressed is faster with 1 MB chunks on Linux, where a wakeup every
/// 256 KB dominates. Other platforms always use 256 KB.
fn inflate_chunk(uncompressed: usize) -> usize {
    #[cfg(target_os = "linux")]
    if uncompressed >= 256 * 1024 * 1024 {
        return 1024 * 1024;
    }
    let _ = uncompressed;
    INFLATE_CHUNK
}

fn inflate_ahead(
    mut reader: Box<dyn Read + Send>,
    jobs: Receiver<FillJob>,
    out: Sender<std::io::Result<(usize, Duration)>>,
) {
    while let Ok(job) = jobs.recv() {
        let started = Instant::now();
        let read = unsafe { reader.read(std::slice::from_raw_parts_mut(job.ptr, job.len)) };
        let inflate = started.elapsed();
        match read {
            Ok(n) => {
                if out.send(Ok((n, inflate))).is_err() {
                    break;
                }
                if n == 0 {
                    break;
                }
            }
            Err(error) => {
                let _ = out.send(Err(error));
                break;
            }
        }
    }
}

pub(super) struct Sheet {
    inflate: Duration,
    strings: StringTable,
    date_styles: Vec<bool>,
    pub open: Duration,
    /// Dropped before `buf` so an in-flight read finishes while the buffer is still alive.
    prefetch: Option<Prefetch>,
    buf: Vec<u8>,
    eof: bool,
    pos: usize,
    row: u32,
    col: u32,
    end_cell: Finder<'static>,
    end_row: Finder<'static>,
    row_open: Finder<'static>,
    needed_patterns: Vec<(u32, Vec<u8>)>,
    needed_finders: Vec<Finder<'static>>,
    needed_columns: Vec<u32>,
    pending: Vec<Cell>,
    pending_at: usize,
    found_scratch: Vec<(u32, Value)>,
    filter_column: Option<u32>,
    filter_min: i64,
    row_nonempty: bool,
    yielded_nonempty: bool,
    data_columns_ready: bool,
    slot_for: Vec<u16>,
    sentinel: u16,
    max_needed_col: u32,
}

impl Sheet {
    pub(super) fn open(path: &std::path::Path, sheet_name: &str) -> Result<Self, ScanError> {
        let started = Instant::now();
        let file = File::open(path).map_err(|error| {
            ScanError::new(
                ERROR_IO,
                format!("failed to open {}: {error}", path.display()),
            )
        })?;
        let mut zip = ZipArchive::new(file).map_err(malformed)?;
        let workbook = read_required(&mut zip, "xl/workbook.xml")?;
        let rels = read_required(&mut zip, "xl/_rels/workbook.xml.rels")?;
        let links = sheet_links(&workbook)?;
        let link = links
            .iter()
            .find(|link| link.name == sheet_name)
            .ok_or_else(|| {
                ScanError::new(
                    ERROR_SHEET_NOT_FOUND,
                    format!("sheet not found: {sheet_name}"),
                )
            })?;
        let rels = relationships(&rels)?;
        let sheet_target = rels
            .iter()
            .find(|rel| rel.kind == RelKind::Worksheet && rel.id == link.id)
            .map(|rel| zip_path(&rel.target))
            .ok_or_else(|| malformed("worksheet relationship is missing"))?;
        let strings = match rels
            .iter()
            .find(|rel| rel.kind == RelKind::SharedStrings)
            .map(|rel| zip_path(&rel.target))
        {
            Some(path) => match read_optional(&mut zip, &path)? {
                Some(bytes) => parse_shared_strings(&bytes)?,
                None => StringTable {
                    buf: Vec::new(),
                    spans: Vec::new(),
                },
            },
            None => StringTable {
                buf: Vec::new(),
                spans: Vec::new(),
            },
        };
        let date_styles = match rels
            .iter()
            .find(|rel| rel.kind == RelKind::Styles)
            .map(|rel| zip_path(&rel.target))
        {
            Some(path) => match read_optional(&mut zip, &path)? {
                Some(bytes) => date_styles(&bytes)?,
                None => Vec::new(),
            },
            None => Vec::new(),
        };
        let mut sheet_entry = zip.by_name(&sheet_target).map_err(malformed)?;
        let (mut buf, mut reader, eof, inflate) = if STREAMING_INFLATE {
            let compression = sheet_entry.compression();
            let compressed_size = sheet_entry.compressed_size();
            let data_start = sheet_entry.data_start();
            let uncompressed = sheet_entry.size() as usize;
            drop(sheet_entry);
            drop(zip);
            let mut file = File::open(path).map_err(|error| {
                ScanError::new(
                    ERROR_IO,
                    format!("failed to reopen {}: {error}", path.display()),
                )
            })?;
            file.seek(SeekFrom::Start(data_start)).map_err(|error| {
                ScanError::new(ERROR_IO, format!("failed to seek sheet entry: {error}"))
            })?;
            // Stream inflate from the local-file payload; do not retain the ~compressed_size Vec.
            let limited = file.take(compressed_size);
            let reader: Box<dyn Read + Send> = match compression {
                CompressionMethod::Stored => Box::new(limited),
                CompressionMethod::Deflated => Box::new(DeflateDecoder::new(limited)),
                other => {
                    return Err(malformed(format!(
                        "unsupported sheet compression method: {other:?}"
                    )));
                }
            };
            let chunk = inflate_chunk(uncompressed);
            (
                Vec::with_capacity(chunk.min(uncompressed.max(1))),
                Some(Prefetch::start(reader, chunk)?),
                false,
                Duration::ZERO,
            )
        } else {
            let mut buf = Vec::with_capacity(sheet_entry.size() as usize);
            let inflate_started = Instant::now();
            sheet_entry
                .read_to_end(&mut buf)
                .map_err(|error| malformed(error.to_string()))?;
            drop(sheet_entry);
            (buf, None, true, inflate_started.elapsed())
        };
        if let Some(prefetch) = reader.as_mut() {
            prefetch.begin(&mut buf)?;
        }
        let open = started.elapsed();
        Ok(Self {
            inflate,
            strings,
            date_styles,
            open,
            prefetch: reader,
            buf,
            eof,
            pos: 0,
            row: 0,
            col: 0,
            end_cell: Finder::new("</c>"),
            end_row: Finder::new("</row>"),
            row_open: Finder::new("<row"),
            needed_patterns: Vec::new(),
            needed_finders: Vec::new(),
            needed_columns: Vec::new(),
            pending: Vec::new(),
            pending_at: 0,
            found_scratch: Vec::with_capacity(8),
            filter_column: None,
            filter_min: 0,
            row_nonempty: false,
            yielded_nonempty: false,
            data_columns_ready: false,
            slot_for: Vec::new(),
            sentinel: u16::MAX,
            max_needed_col: 0,
        })
    }

    pub(super) fn strings(&self) -> &StringTable {
        &self.strings
    }

    pub(super) fn inflate_time(&self) -> Duration {
        self.inflate
    }

    pub(super) fn begin_data_columns(
        &mut self,
        slot_for: &[u16],
        sentinel: u16,
        filter_column: Option<u32>,
        filter_min: i64,
    ) {
        self.data_columns_ready = true;
        self.slot_for.clear();
        self.slot_for.extend_from_slice(slot_for);
        self.sentinel = sentinel;
        self.filter_column = filter_column;
        self.filter_min = filter_min;
        self.yielded_nonempty = self.row_nonempty;
        self.needed_patterns.clear();
        self.needed_finders.clear();
        self.needed_columns.clear();
        for (column, slot) in slot_for.iter().copied().enumerate() {
            if slot == sentinel {
                continue;
            }
            let column = column as u32;
            let mut pattern = b"r=\"".to_vec();
            pattern.extend(column_letters(column));
            self.needed_finders
                .push(Finder::new(pattern.as_slice()).into_owned());
            self.needed_patterns.push((column, pattern));
            self.needed_columns.push(column);
        }
        self.max_needed_col = slot_for
            .iter()
            .enumerate()
            .filter_map(|(column, slot)| {
                if *slot == sentinel {
                    None
                } else {
                    Some(column as u32)
                }
            })
            .max()
            .unwrap_or(0);
    }

    pub(super) fn next_cell(&mut self) -> Result<Option<Cell>, ScanError> {
        if self.data_columns_ready {
            return self.next_selected();
        }
        loop {
            self.ensure(1)?;
            if self.eof && self.pos >= self.buf.len() {
                return Ok(None);
            }
            let slice = self.slice();
            let Some(offset) = memchr::memchr(b'<', slice) else {
                if self.eof {
                    self.pos = self.buf.len();
                    return Ok(None);
                }
                self.pos = self.buf.len();
                self.ensure(1)?;
                continue;
            };
            let start = self.pos + offset;
            let end = self.ensure_tag_closed(start)?;
            let name_at = start + 1;
            if self.buf.get(name_at) == Some(&b'/') {
                if tag_is(&self.buf, name_at + 1, b"row") {
                    self.row = self.row.saturating_add(1);
                    self.col = 0;
                }
                self.pos = end;
                self.compact_if_needed()?;
                continue;
            }
            if tag_is(&self.buf, name_at, b"row") {
                let tag = &self.buf[start..end];
                self.col = 0;
                self.row_nonempty = false;
                if let Some(raw) = attr(tag, b"r") {
                    self.row = row_index(raw)?;
                }
                self.pos = end;
                self.compact_if_needed()?;
                continue;
            }
            if tag_is(&self.buf, name_at, b"c") {
                return self.read_cell(start);
            }
            self.pos = end;
            self.compact_if_needed()?;
        }
    }

    /// Returns the next selected cell. Unselected cells are not visited one by one:
    /// each row is sliced at `</row>`, then only the requested column references are decoded.
    fn next_selected(&mut self) -> Result<Option<Cell>, ScanError> {
        loop {
            if self.pending_at < self.pending.len() {
                let cell = std::mem::replace(
                    &mut self.pending[self.pending_at],
                    Cell {
                        row: 0,
                        column: 0,
                        value: Value::Empty,
                    },
                );
                self.pending_at += 1;
                return Ok(Some(cell));
            }
            self.pending.clear();
            self.pending_at = 0;
            if !self.pull_row()? {
                return Ok(None);
            }
        }
    }

    fn pull_row(&mut self) -> Result<bool, ScanError> {
        loop {
            if self.pos >= self.buf.len() {
                if self.eof {
                    return Ok(false);
                }
                let before = self.buf.len();
                self.pump()?;
                if self.buf.len() == before && self.eof {
                    return Ok(false);
                }
                continue;
            }
            let tail = &self.buf[self.pos..];
            let open = self.row_open.find(tail);
            let close = self.end_row.find(tail);
            match (open, close) {
                (Some(open_at), Some(close_at)) if open_at < close_at => {
                    let start = self.pos + open_at;
                    let tag_end = skip_gt(&self.buf, start)?;
                    let row = if let Some(raw) = attr(&self.buf[start..tag_end], b"r") {
                        row_index(raw)?
                    } else {
                        self.row
                    };
                    let rest = &self.buf[tag_end..];
                    let Some(close_rel) = self.end_row.find(rest) else {
                        if self.eof {
                            return Err(malformed("unclosed row"));
                        }
                        let before = self.buf.len();
                        self.pump()?;
                        if self.buf.len() == before && self.eof {
                            return Err(malformed("unclosed row"));
                        }
                        continue;
                    };
                    let slice_end = tag_end + close_rel;
                    self.collect_row(tag_end, slice_end, row)?;
                    self.row = row;
                    self.pos = slice_end + 6;
                    self.compact_if_needed()?;
                    return Ok(true);
                }
                (_, Some(close_at)) => {
                    let slice_end = self.pos + close_at;
                    let row = self.row;
                    let start = self.pos;
                    self.collect_row(start, slice_end, row)?;
                    self.pos = slice_end + 6;
                    self.compact_if_needed()?;
                    return Ok(true);
                }
                (Some(_), None) | (None, None) => {
                    if self.eof {
                        self.pos = self.buf.len();
                        return Ok(false);
                    }
                    let before = self.buf.len();
                    self.pump()?;
                    if self.buf.len() == before && self.eof {
                        self.pos = self.buf.len();
                        return Ok(false);
                    }
                }
            }
        }
    }

    fn collect_row(&mut self, start: usize, end: usize, row: u32) -> Result<(), ScanError> {
        self.found_scratch.clear();
        let mut other = false;
        let filter_column = self.filter_column;
        let filter_min = self.filter_min;
        let skip_rest = if let Some(filter_column) = filter_column {
            let filter_value = {
                let pattern_index = self
                    .needed_patterns
                    .iter()
                    .position(|(column, _)| *column == filter_column);
                if let Some(pattern_index) = pattern_index {
                    let slice = &self.buf[start..end];
                    decode_needed_column(
                        slice,
                        &self.needed_finders[pattern_index],
                        &self.needed_patterns[pattern_index].1,
                        &self.date_styles,
                        &self.strings,
                    )?
                } else {
                    None
                }
            };
            let rejects = filter_rejects(&filter_value, filter_min);
            if let Some(value) = filter_value {
                if !matches!(value, Value::Empty) {
                    self.found_scratch.push((filter_column, value));
                }
            }
            if rejects {
                if self.found_scratch.is_empty() {
                    other = other_cell_nonempty(&self.buf[start..end], &self.needed_columns)?;
                } else {
                    other = true;
                }
                true
            } else {
                false
            }
        } else {
            false
        };

        if !skip_rest {
            self.walk_needed(start, end)?;
            if self.found_scratch.is_empty() {
                other = other_cell_nonempty(&self.buf[start..end], &self.needed_columns)?;
            }
        }

        for (column, value) in self.found_scratch.drain(..) {
            self.pending.push(Cell { row, column, value });
        }
        if other {
            self.pending.push(Cell {
                row,
                column: 0,
                value: Value::Marked,
            });
        }
        Ok(())
    }

    /// One forward search per requested column. Patterns are left to right, and each
    /// search resumes after the previous hit. A cell that sits earlier in the row is
    /// recovered from the prefix. The filter column is already decoded.
    fn walk_needed(&mut self, start: usize, end: usize) -> Result<(), ScanError> {
        let filter_column = self.filter_column;
        let pattern_count = self.needed_patterns.len();
        let mut cursor = 0usize;
        for index in 0..pattern_count {
            let column = self.needed_patterns[index].0;
            if filter_column.is_some_and(|filter| filter == column) {
                continue;
            }
            let value = {
                let slice = &self.buf[start..end];
                let pattern = &self.needed_patterns[index].1;
                let finder = &self.needed_finders[index];
                let Some(at) = find_cell_ref_from(finder, slice, pattern, cursor) else {
                    continue;
                };
                if at >= cursor {
                    cursor = at.saturating_add(pattern.len()).min(slice.len());
                }
                decode_referenced(slice, at, &self.date_styles, &self.strings)?
            };
            if !matches!(value, Value::Empty) {
                self.found_scratch.push((column, value));
            }
        }
        Ok(())
    }

    fn read_cell(&mut self, start: usize) -> Result<Option<Cell>, ScanError> {
        let end = self.ensure_tag_closed(start)?;
        let self_closing = end >= 2 && self.buf[end - 2] == b'/';
        let (row, column) = {
            let tag = &self.buf[start..end];
            if let Some((row, column)) = ref_in_tag(tag) {
                self.row = row;
                self.col = column;
                (row, column)
            } else {
                (self.row, self.col)
            }
        };
        self.col = self.col.saturating_add(1);
        if self.row_nonempty && self.data_columns_ready && row > 0 && !self.column_needed(column) {
            if column > self.max_needed_col {
                self.skip_rest_of_row(end, self_closing)?;
            } else {
                self.pos = if self_closing {
                    end
                } else {
                    self.ensure_cell_body(end)? + 4
                };
                self.compact_if_needed()?;
            }
            return Ok(Some(Cell {
                row,
                column,
                value: Value::Marked,
            }));
        }
        let (ty, style) = {
            let tag = &self.buf[start..end];
            (
                cell_type(attr(tag, b"t")),
                attr(tag, b"s").and_then(parse_u32),
            )
        };
        let mode = self.cell_mode(row, column);
        if matches!(mode, CellMode::NonemptyOnly) && self.row_nonempty {
            let next = if self_closing {
                end
            } else {
                self.ensure_cell_body(end)? + 4
            };
            self.pos = next;
            self.compact_if_needed()?;
            return Ok(Some(Cell {
                row,
                column,
                value: Value::Marked,
            }));
        }
        if matches!(mode, CellMode::TailSkip) {
            self.skip_rest_of_row(end, self_closing)?;
            return Ok(Some(Cell {
                row,
                column,
                value: Value::Marked,
            }));
        }
        if self_closing {
            self.pos = end;
            self.compact_if_needed()?;
            return Ok(Some(Cell {
                row,
                column,
                value: Value::Empty,
            }));
        }
        let body_start = end;
        let body_end = self.ensure_cell_body(body_start)?;
        let body = &self.buf[body_start..body_end];
        let value = match mode {
            CellMode::Decode => interpret(body, ty, style, &self.date_styles, &self.strings)?,
            CellMode::NonemptyOnly => {
                if cell_body_nonempty(body)? {
                    Value::Marked
                } else {
                    Value::Empty
                }
            }
            CellMode::TailSkip => Value::Marked,
        };
        self.pos = body_end + 4;
        self.compact_if_needed()?;
        if !matches!(value, Value::Empty) {
            self.row_nonempty = true;
        }
        Ok(Some(Cell { row, column, value }))
    }

    fn column_needed(&self, column: u32) -> bool {
        self.slot_for
            .get(column as usize)
            .copied()
            .unwrap_or(self.sentinel)
            != self.sentinel
    }

    fn cell_mode(&self, row: u32, column: u32) -> CellMode {
        if !self.data_columns_ready || row == 0 {
            return CellMode::Decode;
        }
        if column > self.max_needed_col && self.row_nonempty {
            return CellMode::TailSkip;
        }
        let slot = self
            .slot_for
            .get(column as usize)
            .copied()
            .unwrap_or(self.sentinel);
        if slot == self.sentinel {
            CellMode::NonemptyOnly
        } else {
            CellMode::Decode
        }
    }

    fn skip_rest_of_row(&mut self, tag_end: usize, self_closing: bool) -> Result<(), ScanError> {
        let mut cursor = if self_closing {
            tag_end
        } else {
            self.ensure_cell_body(tag_end)? + 4
        };
        loop {
            self.ensure_from(cursor + 1)?;
            if self.eof && cursor >= self.buf.len() {
                return Err(malformed("unclosed row"));
            }
            let slice = &self.buf[cursor..];
            if let Some(rel) = self.end_row.find(slice) {
                self.pos = cursor + rel + 6;
                self.compact_if_needed()?;
                return Ok(());
            }
            if self.eof {
                return Err(malformed("unclosed row"));
            }
            cursor = self.buf.len();
            self.ensure(1)?;
        }
    }

    fn ensure_cell_body(&mut self, from: usize) -> Result<usize, ScanError> {
        loop {
            self.ensure_from(from + 1)?;
            let slice = &self.buf[from..];
            if let Some(rel) = self.end_cell.find(slice) {
                return Ok(from + rel);
            }
            if self.eof {
                return Err(malformed("unclosed cell"));
            }
            self.ensure(self.buf.len() - self.pos + INFLATE_CHUNK)?;
        }
    }

    fn ensure_tag_closed(&mut self, start: usize) -> Result<usize, ScanError> {
        loop {
            self.ensure_from(start + 2)?;
            if let Some(rel) = memchr::memchr(b'>', &self.buf[start..]) {
                return Ok(start + rel + 1);
            }
            if self.eof {
                return Err(malformed("truncated tag"));
            }
            self.pump()?;
        }
    }

    fn slice(&self) -> &[u8] {
        &self.buf[self.pos..]
    }

    fn ensure(&mut self, need: usize) -> Result<(), ScanError> {
        while self.buf.len().saturating_sub(self.pos) < need && !self.eof {
            self.pump()?;
        }
        Ok(())
    }

    fn ensure_from(&mut self, absolute: usize) -> Result<(), ScanError> {
        while self.buf.len() < absolute && !self.eof {
            self.pump()?;
        }
        Ok(())
    }

    fn pump(&mut self) -> Result<(), ScanError> {
        let Some(mut prefetch) = self.prefetch.take() else {
            self.eof = true;
            return Ok(());
        };
        let grew = match prefetch.pull(&mut self.buf, &mut self.inflate) {
            Ok(grew) => grew,
            Err(error) => return Err(error),
        };
        self.prefetch = Some(prefetch);
        if !grew {
            self.eof = true;
        }
        Ok(())
    }

    fn compact_if_needed(&mut self) -> Result<(), ScanError> {
        if !STREAMING_INFLATE || self.pos < COMPACT_THRESHOLD {
            return Ok(());
        }
        if let Some(mut prefetch) = self.prefetch.take() {
            if prefetch.inflight {
                let n = match prefetch.finish(&mut self.buf, &mut self.inflate) {
                    Ok(n) => n,
                    Err(error) => return Err(error),
                };
                if n == 0 {
                    self.eof = true;
                }
            }
            self.prefetch = Some(prefetch);
        }
        let remain = self.buf.len() - self.pos;
        self.buf.copy_within(self.pos.., 0);
        self.buf.truncate(remain);
        self.pos = 0;
        if !self.eof {
            if let Some(mut prefetch) = self.prefetch.take() {
                prefetch.begin(&mut self.buf)?;
                self.prefetch = Some(prefetch);
            }
        }
        Ok(())
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CellType {
    None,
    Shared,
    Inline,
    Bool,
    Number,
    Error,
    Date,
    Str,
    Other,
}

fn cell_type(value: Option<&[u8]>) -> CellType {
    match value {
        None => CellType::None,
        Some(b"s") => CellType::Shared,
        Some(b"inlineStr" | b"is") => CellType::Inline,
        Some(b"b") => CellType::Bool,
        Some(b"n") => CellType::Number,
        Some(b"e") => CellType::Error,
        Some(b"d") => CellType::Date,
        Some(b"str") => CellType::Str,
        Some(_) => CellType::Other,
    }
}

fn cell_body_nonempty(body: &[u8]) -> Result<bool, ScanError> {
    if has_formula(body) {
        return Ok(true);
    }
    let value = trim_ascii(element_text(body, b"v")?);
    if !value.is_empty() {
        return Ok(true);
    }
    if find_tag(body, 0, b"is").is_some() {
        let mut buf = Vec::new();
        append_text(body, &mut buf)?;
        if !buf.is_empty() {
            return Ok(true);
        }
    }
    let text = trim_ascii(element_text(body, b"t")?);
    Ok(!text.is_empty())
}

fn interpret(
    body: &[u8],
    ty: CellType,
    style: Option<u32>,
    date_styles: &[bool],
    strings: &StringTable,
) -> Result<Value, ScanError> {
    let formula = has_formula(body);
    let date = is_date_style(date_styles, style) && matches!(ty, CellType::None | CellType::Number);
    if formula {
        return Ok(Value::Formula);
    }
    match ty {
        CellType::Error => Ok(Value::Error),
        CellType::Date => Ok(Value::Date),
        _ if date => Ok(Value::Date),
        CellType::Bool => Ok(Value::Bool(parse_bool(element_text(body, b"v")?)?)),
        CellType::Shared => shared_value(body, strings, true),
        CellType::Inline => inline_value(body, true),
        CellType::Str => {
            let text = owned_text(element_text(body, b"v")?)?;
            if text.is_empty() {
                Ok(Value::Empty)
            } else {
                Ok(Value::Plain(text))
            }
        }
        CellType::Number | CellType::None => {
            let raw = element_text(body, b"v")?;
            let trimmed = trim_ascii(raw);
            if trimmed.is_empty() {
                return Ok(Value::Empty);
            }
            match number_value(trimmed) {
                Value::BadNumber if ty == CellType::None => Ok(Value::Plain(owned_text(trimmed)?)),
                other => Ok(other),
            }
        }
        CellType::Other => Err(malformed("unsupported cell type")),
    }
}

fn shared_value(body: &[u8], strings: &StringTable, decode: bool) -> Result<Value, ScanError> {
    let raw = trim_ascii(element_text(body, b"v")?);
    if raw.is_empty() {
        return Ok(Value::Empty);
    }
    let index = parse_u32(raw).ok_or_else(|| malformed("shared string index"))?;
    if !strings.has_text(index)? {
        return Ok(Value::Empty);
    }
    if decode {
        Ok(Value::Shared(index))
    } else {
        Ok(Value::Marked)
    }
}

fn inline_value(body: &[u8], decode: bool) -> Result<Value, ScanError> {
    let mut buf = Vec::new();
    append_text(body, &mut buf)?;
    if buf.is_empty() {
        Ok(Value::Empty)
    } else if decode {
        let text = String::from_utf8(buf).map_err(|_| malformed("inline string is not UTF-8"))?;
        Ok(Value::Inline(text))
    } else {
        Ok(Value::Marked)
    }
}

fn number_value(bytes: &[u8]) -> Value {
    if looks_like_int(bytes) {
        if let Some(value) = parse_i64(bytes) {
            if value.unsigned_abs() <= MAX_EXACT_INTEGER_MAGNITUDE {
                return Value::Int(value);
            }
            return Value::Float(value as f64);
        }
    }
    let Ok(text) = std::str::from_utf8(bytes) else {
        return Value::BadNumber;
    };
    let Ok(value) = text.parse::<f64>() else {
        return Value::BadNumber;
    };
    match classify_float(value) {
        Some(Held::Int(value)) => Value::Int(value),
        Some(Held::Float(value)) => Value::Float(value),
        _ => Value::BadNumber,
    }
}

fn parse_shared_strings(xml: &[u8]) -> Result<StringTable, ScanError> {
    let mut table = StringTable {
        buf: Vec::with_capacity(xml.len() / 2),
        spans: Vec::new(),
    };
    if let Some(count) = preamble_u32(xml, b"uniqueCount") {
        table.spans.reserve(count as usize);
    }
    let mut index = 0;
    while index < xml.len() {
        let Some(offset) = memchr::memchr(b'<', &xml[index..]) else {
            break;
        };
        let start = index + offset;
        if !tag_is(xml, start + 1, b"si") {
            index = start + 1;
            continue;
        }
        let gt = skip_gt(xml, start)?;
        if gt >= 2 && xml[gt - 2] == b'/' {
            let buf_start = u32::try_from(table.buf.len())
                .map_err(|_| malformed("shared string table exceeds 4 GiB"))?;
            table.spans.push((buf_start, 0));
            index = gt;
            continue;
        }
        let close =
            find_close(xml, gt, b"si").ok_or_else(|| malformed("unclosed shared string"))?;
        let buf_start = u32::try_from(table.buf.len())
            .map_err(|_| malformed("shared string table exceeds 4 GiB"))?;
        append_text(&xml[gt..close], &mut table.buf)?;
        let len = u32::try_from(table.buf.len() - buf_start as usize)
            .map_err(|_| malformed("shared string exceeds 4 GiB"))?;
        table.spans.push((buf_start, len));
        index = skip_gt(xml, close)?;
    }
    Ok(table)
}

fn append_text(body: &[u8], out: &mut Vec<u8>) -> Result<(), ScanError> {
    let mut index = 0;
    while index < body.len() {
        let Some(offset) = memchr::memchr(b'<', &body[index..]) else {
            break;
        };
        let start = index + offset;
        if body.get(start + 1) == Some(&b'/') {
            index = start + 1;
            continue;
        }
        if tag_is(body, start + 1, b"rPh") {
            let Some(close) = find_close(body, start, b"rPh") else {
                break;
            };
            index = skip_gt(body, close)?;
            continue;
        }
        if tag_is(body, start + 1, b"t") {
            let gt = skip_gt(body, start)?;
            if gt >= 2 && body[gt - 2] == b'/' {
                index = gt;
                continue;
            }
            let close = find_close(body, gt, b"t").ok_or_else(|| malformed("unclosed text"))?;
            unescape(&body[gt..close], out)?;
            index = skip_gt(body, close)?;
            continue;
        }
        index = start + 1;
    }
    Ok(())
}

fn date_styles(xml: &[u8]) -> Result<Vec<bool>, ScanError> {
    let mut custom = Vec::new();
    let mut index = 0;
    while let Some(start) = find_tag(xml, index, b"numFmt") {
        let gt = skip_gt(xml, start)?;
        let tag = &xml[start..gt];
        if let (Some(id), Some(code)) = (attr(tag, b"numFmtId"), attr(tag, b"formatCode")) {
            if let Some(id) = parse_u32(id) {
                custom.push((id, format_is_date(code)));
            }
        }
        index = gt;
    }
    let Some(region) = element_inner(xml, b"cellXfs") else {
        return Ok(Vec::new());
    };
    let mut styles = Vec::new();
    let mut index = 0;
    while let Some(start) = find_tag(region, index, b"xf") {
        let gt = skip_gt(region, start)?;
        let tag = &region[start..gt];
        let date = attr(tag, b"numFmtId")
            .and_then(parse_u32)
            .is_some_and(|id| is_date_id(id, &custom));
        styles.push(date);
        index = gt;
    }
    Ok(styles)
}

fn is_date_id(id: u32, custom: &[(u32, bool)]) -> bool {
    if let Some((_, date)) = custom.iter().find(|(candidate, _)| *candidate == id) {
        return *date;
    }
    matches!(id, 14..=22 | 27..=36 | 45 | 47 | 50..=58)
}

fn format_is_date(code: &[u8]) -> bool {
    let mut index = 0;
    while index < code.len() {
        match code[index] {
            b'"' => {
                index += 1;
                while index < code.len() && code[index] != b'"' {
                    index += 1;
                }
                index += 1;
            }
            b'\\' => index = index.saturating_add(2),
            b'[' => {
                while index < code.len() && code[index] != b']' {
                    index += 1;
                }
                index += 1;
            }
            b'y' | b'Y' | b'd' | b'D' | b'h' | b'H' | b's' | b'S' => return true,
            _ => index += 1,
        }
    }
    false
}

fn is_date_style(styles: &[bool], style: Option<u32>) -> bool {
    style
        .and_then(|id| styles.get(id as usize).copied())
        .unwrap_or(false)
}

struct SheetLink {
    name: String,
    id: String,
}

fn sheet_links(xml: &[u8]) -> Result<Vec<SheetLink>, ScanError> {
    let mut links = Vec::new();
    let mut index = 0;
    while let Some(start) = find_tag(xml, index, b"sheet") {
        let gt = skip_gt(xml, start)?;
        let tag = &xml[start..gt];
        let name = attr(tag, b"name").ok_or_else(|| malformed("sheet is missing a name"))?;
        let id = attr(tag, b"r:id")
            .or_else(|| attr(tag, b"id"))
            .ok_or_else(|| malformed("sheet is missing a relationship id"))?;
        links.push(SheetLink {
            name: owned_text(name)?,
            id: owned_text(id)?,
        });
        index = gt;
    }
    Ok(links)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum RelKind {
    Worksheet,
    SharedStrings,
    Styles,
    Other,
}

struct Relationship {
    id: String,
    target: String,
    kind: RelKind,
}

fn relationships(xml: &[u8]) -> Result<Vec<Relationship>, ScanError> {
    let mut rels = Vec::new();
    let mut index = 0;
    while let Some(start) = find_tag(xml, index, b"Relationship") {
        let gt = skip_gt(xml, start)?;
        let tag = &xml[start..gt];
        let id = attr(tag, b"Id").ok_or_else(|| malformed("relationship id"))?;
        let target = attr(tag, b"Target").ok_or_else(|| malformed("relationship target"))?;
        let kind = attr(tag, b"Type").map(rel_kind).unwrap_or(RelKind::Other);
        rels.push(Relationship {
            id: owned_text(id)?,
            target: owned_text(target)?,
            kind,
        });
        index = gt;
    }
    Ok(rels)
}

fn rel_kind(value: &[u8]) -> RelKind {
    if value.ends_with(b"/worksheet") {
        RelKind::Worksheet
    } else if value.ends_with(b"/sharedStrings") {
        RelKind::SharedStrings
    } else if value.ends_with(b"/styles") {
        RelKind::Styles
    } else {
        RelKind::Other
    }
}

fn zip_path(target: &str) -> String {
    let target = target.replace('\\', "/");
    let target = target.strip_prefix('/').unwrap_or(&target);
    if target.starts_with("xl/") {
        target.to_owned()
    } else {
        format!("xl/{target}")
    }
}

fn read_required(zip: &mut ZipArchive<File>, name: &str) -> Result<Vec<u8>, ScanError> {
    read_optional(zip, name)?.ok_or_else(|| malformed(format!("missing {name}")))
}

fn read_optional(zip: &mut ZipArchive<File>, name: &str) -> Result<Option<Vec<u8>>, ScanError> {
    match zip.by_name(name) {
        Ok(mut entry) => {
            let mut buf = Vec::with_capacity(entry.size() as usize);
            entry.read_to_end(&mut buf).map_err(malformed)?;
            Ok(Some(buf))
        }
        Err(ZipError::FileNotFound) => Ok(None),
        Err(error) => Err(malformed(error)),
    }
}

fn has_formula(body: &[u8]) -> bool {
    let mut index = 0;
    while let Some(offset) = memchr::memchr(b'<', &body[index..]) {
        let start = index + offset;
        if tag_is(body, start + 1, b"f") {
            return true;
        }
        index = start + 1;
    }
    false
}

fn element_text<'a>(body: &'a [u8], name: &[u8]) -> Result<&'a [u8], ScanError> {
    let mut index = 0;
    while let Some(offset) = memchr::memchr(b'<', &body[index..]) {
        let start = index + offset;
        if body.get(start + 1) == Some(&b'/') {
            index = start + 1;
            continue;
        }
        if tag_is(body, start + 1, name) {
            let gt = skip_gt(body, start)?;
            if gt >= 2 && body[gt - 2] == b'/' {
                return Ok(b"");
            }
            let close =
                find_close(body, gt, name).ok_or_else(|| malformed("unclosed cell value"))?;
            return Ok(&body[gt..close]);
        }
        index = start + 1;
    }
    Ok(b"")
}

fn element_inner<'a>(xml: &'a [u8], name: &[u8]) -> Option<&'a [u8]> {
    let start = find_tag(xml, 0, name)?;
    let gt = skip_gt(xml, start).ok()?;
    if gt >= 2 && xml[gt - 2] == b'/' {
        return Some(b"");
    }
    let close = find_close(xml, gt, name)?;
    Some(&xml[gt..close])
}

fn find_tag(xml: &[u8], from: usize, name: &[u8]) -> Option<usize> {
    let mut index = from;
    while let Some(offset) = memchr::memchr(b'<', &xml[index..]) {
        let start = index + offset;
        if tag_is(xml, start + 1, name) {
            return Some(start);
        }
        index = start + 1;
    }
    None
}

fn find_close(xml: &[u8], from: usize, name: &[u8]) -> Option<usize> {
    let mut index = from;
    while let Some(offset) = memchr::memchr(b'<', &xml[index..]) {
        let start = index + offset;
        if xml.get(start + 1) == Some(&b'/') && tag_is(xml, start + 2, name) {
            return Some(start);
        }
        index = start + 1;
    }
    None
}

fn tag_is(xml: &[u8], at: usize, name: &[u8]) -> bool {
    let Some(rest) = xml.get(at..).and_then(|bytes| bytes.strip_prefix(name)) else {
        return false;
    };
    matches!(
        rest.first(),
        Some(b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n')
    )
}

fn skip_gt(xml: &[u8], start: usize) -> Result<usize, ScanError> {
    memchr::memchr(b'>', &xml[start..])
        .map(|offset| start + offset + 1)
        .ok_or_else(|| malformed("truncated tag"))
}

fn attr<'a>(tag: &'a [u8], want: &[u8]) -> Option<&'a [u8]> {
    let mut index = 0;
    while index < tag.len() && tag[index] != b' ' && tag[index] != b'>' {
        index += 1;
    }
    while index < tag.len() {
        while index < tag.len() && tag[index].is_ascii_whitespace() {
            index += 1;
        }
        if index >= tag.len() || tag[index] == b'>' || tag[index] == b'/' {
            break;
        }
        let name_start = index;
        while index < tag.len()
            && tag[index] != b'='
            && !tag[index].is_ascii_whitespace()
            && tag[index] != b'>'
            && tag[index] != b'/'
        {
            index += 1;
        }
        let name = &tag[name_start..index];
        while index < tag.len() && tag[index].is_ascii_whitespace() {
            index += 1;
        }
        if index >= tag.len() || tag[index] != b'=' {
            continue;
        }
        index += 1;
        while index < tag.len() && tag[index].is_ascii_whitespace() {
            index += 1;
        }
        if index >= tag.len() {
            break;
        }
        let quote = tag[index];
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        index += 1;
        let value_start = index;
        while index < tag.len() && tag[index] != quote {
            index += 1;
        }
        let value = &tag[value_start..index];
        if index < tag.len() {
            index += 1;
        }
        if name == want {
            return Some(value);
        }
    }
    None
}

fn preamble_u32(xml: &[u8], name: &[u8]) -> Option<u32> {
    let head = &xml[..xml.len().min(512)];
    let start = find_tag(head, 0, b"sst")?;
    let gt = skip_gt(head, start).ok()?;
    attr(&head[start..gt], name).and_then(parse_u32)
}

fn ref_in_tag(tag: &[u8]) -> Option<(u32, u32)> {
    let mut index = 0;
    while index + 3 < tag.len() {
        if (index == 0 || tag[index - 1].is_ascii_whitespace())
            && tag[index] == b'r'
            && tag[index + 1] == b'='
            && (tag[index + 2] == b'"' || tag[index + 2] == b'\'')
        {
            let quote = tag[index + 2];
            let value_start = index + 3;
            let value_end = tag[value_start..]
                .iter()
                .position(|byte| *byte == quote)
                .map(|offset| value_start + offset)?;
            return cell_ref(&tag[value_start..value_end]).ok();
        }
        index += 1;
    }
    None
}

fn column_letters(column: u32) -> Vec<u8> {
    let mut number = column + 1;
    let mut letters = Vec::new();
    while number > 0 {
        number -= 1;
        letters.push(b'A' + (number % 26) as u8);
        number /= 26;
    }
    letters.reverse();
    letters
}

fn find_cell_ref_from(finder: &Finder, slice: &[u8], pattern: &[u8], from: usize) -> Option<usize> {
    let from = from.min(slice.len());
    if let Some(relative) = find_cell_ref_with(finder, &slice[from..], pattern) {
        return Some(from + relative);
    }
    if from == 0 {
        return None;
    }
    find_cell_ref_with(finder, &slice[..from], pattern)
}

fn find_cell_ref_with(finder: &Finder, slice: &[u8], pattern: &[u8]) -> Option<usize> {
    let mut from = 0;
    while let Some(rel) = finder.find(&slice[from..]) {
        let at = from + rel;
        let after = at + pattern.len();
        if slice.get(after).is_some_and(|byte| byte.is_ascii_digit()) && cell_tag_at(slice, at) {
            return Some(at);
        }
        from = at + 1;
    }
    None
}

fn decode_needed_column(
    slice: &[u8],
    finder: &Finder,
    pattern: &[u8],
    date_styles: &[bool],
    strings: &StringTable,
) -> Result<Option<Value>, ScanError> {
    let Some(at) = find_cell_ref_with(finder, slice, pattern) else {
        return Ok(None);
    };
    Ok(Some(decode_referenced(slice, at, date_styles, strings)?))
}

fn filter_rejects(value: &Option<Value>, minimum: i64) -> bool {
    match value {
        None | Some(Value::Empty) => true,
        Some(Value::Int(value)) => *value < minimum,
        Some(Value::Float(value)) => *value < minimum as f64,
        Some(_) => false,
    }
}

fn cell_tag_at(slice: &[u8], ref_at: usize) -> bool {
    let mut index = ref_at;
    while index > 0 && slice[index] != b'<' {
        index -= 1;
        if ref_at - index > 160 {
            return false;
        }
    }
    tag_is(slice, index + 1, b"c")
}

fn decode_referenced(
    slice: &[u8],
    ref_at: usize,
    date_styles: &[bool],
    strings: &StringTable,
) -> Result<Value, ScanError> {
    if let Some(value) = decode_plain_value(slice, ref_at, strings)? {
        return Ok(value);
    }
    let mut tag_start = ref_at;
    while tag_start > 0 && slice[tag_start] != b'<' {
        tag_start -= 1;
    }
    let open_end = skip_gt(slice, tag_start)?;
    if open_end >= 2 && slice[open_end - 2] == b'/' {
        return Ok(Value::Empty);
    }
    let close = find_cell_close(slice, open_end)?;
    let ty = cell_type(attr(&slice[tag_start..open_end], b"t"));
    let style = attr(&slice[tag_start..open_end], b"s").and_then(parse_u32);
    interpret(&slice[open_end..close], ty, style, date_styles, strings)
}

/// `<c r="A1" t="s"><v>12</v></c>` and `<c r="A1"><v>12</v></c>`.
/// Styled, formula, inline, and other cells return None so the general parser runs.
fn decode_plain_value(
    slice: &[u8],
    ref_at: usize,
    strings: &StringTable,
) -> Result<Option<Value>, ScanError> {
    if ref_at < 3 || slice.get(ref_at - 3..ref_at) != Some(b"<c ".as_slice()) {
        return Ok(None);
    }
    let mut i = ref_at + 3;
    if slice.get(i).is_none_or(|byte| !byte.is_ascii_alphabetic()) {
        return Ok(None);
    }
    i += 1;
    while slice.get(i).is_some_and(u8::is_ascii_alphabetic) {
        i += 1;
    }
    if slice.get(i).is_none_or(|byte| !byte.is_ascii_digit()) {
        return Ok(None);
    }
    while slice.get(i).is_some_and(u8::is_ascii_digit) {
        i += 1;
    }
    if slice.get(i) != Some(&b'"') {
        return Ok(None);
    }
    i += 1;
    let ty = if slice
        .get(i..)
        .is_some_and(|rest| rest.starts_with(b" t=\"s\""))
    {
        i += 6;
        CellType::Shared
    } else if slice
        .get(i..)
        .is_some_and(|rest| rest.starts_with(b" t=\"n\""))
    {
        i += 6;
        CellType::Number
    } else if slice.get(i) == Some(&b'>') {
        CellType::None
    } else {
        return Ok(None);
    };
    if slice.get(i) != Some(&b'>') {
        return Ok(None);
    }
    i += 1;
    let Some(raw) = slice.get(i..).and_then(|body| body.strip_prefix(b"<v>")) else {
        return Ok(None);
    };
    let window = &raw[..raw.len().min(128)];
    let Some(end) = memchr::memchr(b'<', window) else {
        return Ok(None);
    };
    if !window[end..].starts_with(b"</v>") {
        return Ok(None);
    }
    let mut rest = &raw[end + 4..];
    while rest.first().is_some_and(u8::is_ascii_whitespace) {
        rest = &rest[1..];
    }
    if !rest.starts_with(b"</c") {
        return Ok(None);
    }
    let text = &window[..end];
    match ty {
        CellType::Shared => {
            let index = parse_u32(text).ok_or_else(|| malformed("shared string index"))?;
            if !strings.has_text(index)? {
                return Ok(Some(Value::Empty));
            }
            Ok(Some(Value::Shared(index)))
        }
        CellType::Number | CellType::None => {
            let trimmed = trim_ascii(text);
            if trimmed.is_empty() {
                return Ok(Some(Value::Empty));
            }
            match number_value(trimmed) {
                Value::BadNumber if ty == CellType::None => Ok(None),
                other => Ok(Some(other)),
            }
        }
        _ => Ok(None),
    }
}

fn other_cell_nonempty(slice: &[u8], needed: &[u32]) -> Result<bool, ScanError> {
    let mut index = 0;
    while let Some(offset) = memchr::memchr(b'<', &slice[index..]) {
        let start = index + offset;
        if !tag_is(slice, start + 1, b"c") {
            index = start + 1;
            continue;
        }
        let open_end = skip_gt(slice, start)?;
        let column = attr(&slice[start..open_end], b"r")
            .map(cell_ref)
            .transpose()?
            .map(|(_, column)| column);
        let selected = column.is_some_and(|column| needed.contains(&column));
        if open_end >= 2 && slice[open_end - 2] == b'/' {
            index = open_end;
            continue;
        }
        let close = find_cell_close(slice, open_end)?;
        let after = skip_gt(slice, close)?;
        if !selected && cell_body_nonempty(&slice[open_end..close])? {
            return Ok(true);
        }
        index = after;
    }
    Ok(false)
}

fn find_cell_close(buf: &[u8], mut index: usize) -> Result<usize, ScanError> {
    while index + 3 < buf.len() {
        if buf[index] == b'<' && buf[index + 1] == b'/' && tag_is(buf, index + 2, b"c") {
            return Ok(index);
        }
        index += 1;
    }
    Err(malformed("unclosed cell"))
}

fn cell_ref(bytes: &[u8]) -> Result<(u32, u32), ScanError> {
    let mut index = 0;
    let mut column: u32 = 0;
    let mut saw_column = false;
    while index < bytes.len() && bytes[index].is_ascii_alphabetic() {
        let letter = bytes[index].to_ascii_uppercase();
        column = column
            .checked_mul(26)
            .and_then(|value| value.checked_add(u32::from(letter - b'A' + 1)))
            .ok_or_else(|| malformed("cell column is too large"))?;
        saw_column = true;
        index += 1;
    }
    if !saw_column || column == 0 {
        return Err(malformed("cell reference"));
    }
    let row = row_index(&bytes[index..])?;
    Ok((row, column - 1))
}

fn row_index(bytes: &[u8]) -> Result<u32, ScanError> {
    let number = parse_u32(bytes).ok_or_else(|| malformed("row number"))?;
    number.checked_sub(1).ok_or_else(|| malformed("row number"))
}

fn parse_bool(bytes: &[u8]) -> Result<bool, ScanError> {
    match trim_ascii(bytes) {
        b"1" => Ok(true),
        b"0" => Ok(false),
        _ => Err(malformed("boolean cell")),
    }
}

fn looks_like_int(bytes: &[u8]) -> bool {
    let rest = bytes.strip_prefix(b"-").unwrap_or(bytes);
    !rest.is_empty() && rest.iter().all(u8::is_ascii_digit)
}

fn parse_i64(bytes: &[u8]) -> Option<i64> {
    let (negative, digits) = match bytes.split_first() {
        Some((b'-', rest)) => (true, rest),
        _ => (false, bytes),
    };
    if digits.is_empty() {
        return None;
    }
    let mut value: i64 = 0;
    for byte in digits {
        let digit = byte.wrapping_sub(b'0');
        if digit > 9 {
            return None;
        }
        value = value.checked_mul(10)?.checked_add(i64::from(digit))?;
    }
    if negative {
        value = value.checked_neg()?;
    }
    Some(value)
}

fn parse_u32(bytes: &[u8]) -> Option<u32> {
    let bytes = trim_ascii(bytes);
    if bytes.is_empty() {
        return None;
    }
    let mut value: u32 = 0;
    for byte in bytes {
        let digit = byte.wrapping_sub(b'0');
        if digit > 9 {
            return None;
        }
        value = value.checked_mul(10)?.checked_add(u32::from(digit))?;
    }
    Some(value)
}

fn trim_ascii(bytes: &[u8]) -> &[u8] {
    let start = bytes
        .iter()
        .position(|byte| !byte.is_ascii_whitespace())
        .unwrap_or(bytes.len());
    let end = bytes
        .iter()
        .rposition(|byte| !byte.is_ascii_whitespace())
        .map(|index| index + 1)
        .unwrap_or(start);
    &bytes[start..end]
}

fn owned_text(bytes: &[u8]) -> Result<String, ScanError> {
    let mut buf = Vec::with_capacity(bytes.len());
    unescape(bytes, &mut buf)?;
    String::from_utf8(buf).map_err(|_| malformed("text is not UTF-8"))
}

fn unescape(bytes: &[u8], out: &mut Vec<u8>) -> Result<(), ScanError> {
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] != b'&' {
            let end = memchr::memchr(b'&', &bytes[index..])
                .map(|offset| index + offset)
                .unwrap_or(bytes.len());
            out.extend_from_slice(&bytes[index..end]);
            index = end;
            continue;
        }
        let Some(offset) = memchr::memchr(b';', &bytes[index..]) else {
            return Err(malformed("unterminated character reference"));
        };
        let entity = &bytes[index + 1..index + offset];
        match entity {
            b"amp" => out.push(b'&'),
            b"lt" => out.push(b'<'),
            b"gt" => out.push(b'>'),
            b"quot" => out.push(b'"'),
            b"apos" => out.push(b'\''),
            _ if entity.first() == Some(&b'#') => push_reference(out, &entity[1..])?,
            _ => return Err(malformed("unknown character reference")),
        }
        index += offset + 1;
    }
    Ok(())
}

fn push_reference(out: &mut Vec<u8>, entity: &[u8]) -> Result<(), ScanError> {
    let code = if let Some(hex) = entity
        .strip_prefix(b"x")
        .or_else(|| entity.strip_prefix(b"X"))
    {
        let text = std::str::from_utf8(hex).map_err(|_| malformed("character reference"))?;
        u32::from_str_radix(text, 16).map_err(|_| malformed("character reference"))?
    } else {
        parse_u32(entity).ok_or_else(|| malformed("character reference"))?
    };
    let ch = char::from_u32(code).ok_or_else(|| malformed("character reference"))?;
    let mut buf = [0u8; 4];
    out.extend_from_slice(ch.encode_utf8(&mut buf).as_bytes());
    Ok(())
}
