use std::fs::File;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;

use ferrum_excel::{
    scan_path, CellKind, Outcome, ScanOptions, CELL_INT, CELL_STRING, ERROR_AMBIGUOUS_HEADER,
    ERROR_DUPLICATE_NAME, ERROR_EMPTY_NAME, ERROR_HEADER_NOT_FOUND, ERROR_MALFORMED,
    ERROR_NON_NUMERIC_FILTER, ERROR_OVERSIZED_ROW, ERROR_SHEET_NOT_FOUND, ERROR_UNSUPPORTED,
};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

#[test]
fn projects_reordered_columns_and_skips_gaps() {
    let path = write_book(
        "reorder",
        "Data",
        &[
            row(1, &[(0, text("Name")), (2, text("Amount"))]),
            row(2, &[(0, text("a")), (2, num(10))]),
            row(4, &[(0, text("b")), (2, num(3))]),
        ],
    );
    let columns = ["Amount", "Name"];
    let mut seen = Vec::new();
    let summary = scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        assert!(!batch.source_rows.is_empty());
        for index in 0..batch.source_rows.len() {
            let amount = batch.cell(index, 0);
            let name = batch.cell(index, 1);
            seen.push((
                batch.source_rows[index],
                amount.int_value,
                batch.text(name).unwrap().to_owned(),
            ));
        }
        0
    })
    .unwrap();
    assert_eq!(summary.outcome, Outcome::Completed);
    assert_eq!(seen, vec![(2, 10, "a".to_owned()), (4, 3, "b".to_owned())]);
    assert_eq!(summary.timings.batches, 1);
}

#[test]
fn out_of_order_cells_in_a_row_are_still_projected() {
    let path = write_book(
        "outoforder",
        "Data",
        &[
            row(
                1,
                &[(0, text("Name")), (1, text("Amount")), (2, text("Note"))],
            ),
            row(2, &[(2, text("z")), (0, text("a")), (1, num(10))]),
        ],
    );
    let columns = ["Note", "Name", "Amount"];
    let mut seen = Vec::new();
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        for index in 0..batch.source_rows.len() {
            seen.push((
                batch.text(batch.cell(index, 0)).unwrap().to_owned(),
                batch.text(batch.cell(index, 1)).unwrap().to_owned(),
                batch.cell(index, 2).int_value,
            ));
        }
        0
    })
    .unwrap();
    assert_eq!(seen, vec![("z".to_owned(), "a".to_owned(), 10)]);
}

#[test]
fn blank_middle_cell_is_null_and_empty_rows_are_skipped() {
    let path = write_book(
        "sparse",
        "Data",
        &[
            row(1, &[(0, text("A")), (1, text("B")), (2, text("C"))]),
            row(2, &[(0, text("left")), (2, text("right"))]),
            row(3, &[(1, inline(""))]),
            row(5, &[(0, text("z")), (1, text("y")), (2, text("x"))]),
        ],
    );
    let columns = ["A", "B", "C"];
    let mut rows = Vec::new();
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        for index in 0..batch.source_rows.len() {
            rows.push((
                batch.source_rows[index],
                kind_text(batch, index, 0),
                ferrum_excel::PreparedBatch::kind(batch.cell(index, 1)),
                kind_text(batch, index, 2),
            ));
        }
        0
    })
    .unwrap();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].0, 2);
    assert_eq!(rows[0].1.as_deref(), Some("left"));
    assert_eq!(rows[0].2, CellKind::Null);
    assert_eq!(rows[0].3.as_deref(), Some("right"));
    assert_eq!(rows[1].0, 5);
}

#[test]
fn filter_on_either_side_and_blank_filter_fails() {
    let path = write_book(
        "filter",
        "Data",
        &[
            row(
                1,
                &[(0, text("Name")), (1, text("Amount")), (2, text("Note"))],
            ),
            row(2, &[(0, text("low")), (1, num(5)), (2, text("n"))]),
            row(3, &[(0, text("high")), (1, num(20)), (2, text("y"))]),
            row(4, &[(0, text("blank")), (2, text("z"))]),
            row(5, &[(0, text("edge")), (1, num(10)), (2, text("e"))]),
        ],
    );
    let projected = ["Note"];
    let mut notes = Vec::new();
    scan_path(
        path.as_path(),
        opts("Data", &projected, Some(("Amount", 10))),
        |batch| {
            for index in 0..batch.source_rows.len() {
                notes.push(batch.text(batch.cell(index, 0)).unwrap().to_owned());
            }
            0
        },
    )
    .unwrap();
    assert_eq!(notes, vec!["y".to_owned(), "e".to_owned()]);
}

#[test]
fn non_numeric_filter_reports_the_cell() {
    let path = write_book(
        "textfilter",
        "Sheet",
        &[
            row(1, &[(0, text("Amount"))]),
            row(2, &[(0, text("P000001"))]),
        ],
    );
    let columns = ["Amount"];
    let error = scan_path(
        path.as_path(),
        opts("Sheet", &columns, Some(("Amount", 1))),
        |_| 0,
    )
    .unwrap_err();
    assert_eq!(error.code, ERROR_NON_NUMERIC_FILTER);
    assert!(error.message.contains("Sheet!A2"), "{}", error.message);
    assert_eq!(error.row, 2);
    assert_eq!(error.column, 1);
}

#[test]
fn leading_zeroes_and_identifiers_stay_text() {
    let path = write_book(
        "zeroes",
        "Data",
        &[
            row(1, &[(0, text("Id")), (1, text("Shared"))]),
            row(2, &[(0, inline("00012")), (1, shared("P000001"))]),
        ],
    );
    let columns = ["Id", "Shared"];
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        assert_eq!(batch.text(batch.cell(0, 0)).unwrap(), "00012");
        assert_eq!(batch.cell(0, 0).ty, CELL_STRING);
        assert_eq!(batch.text(batch.cell(0, 1)).unwrap(), "P000001");
        assert_ne!(batch.cell(0, 1).ty, CELL_INT);
        0
    })
    .unwrap();
}

#[test]
fn bools_fractions_and_exact_integers() {
    let path = write_book(
        "types",
        "Data",
        &[
            row(1, &[(0, text("B")), (1, text("I")), (2, text("F"))]),
            row(2, &[(0, boolean(true)), (1, num(42)), (2, num_f(1.5))]),
            row(
                3,
                &[
                    (0, boolean(false)),
                    (1, num(9_007_199_254_740_992.0)),
                    (2, num_f(0.1)),
                ],
            ),
        ],
    );
    let columns = ["B", "I", "F"];
    let mut kinds = Vec::new();
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        for index in 0..batch.source_rows.len() {
            kinds.push((
                ferrum_excel::PreparedBatch::kind(batch.cell(index, 0)),
                batch.cell(index, 0).bool_value,
                batch.cell(index, 1).ty,
                batch.cell(index, 1).int_value,
                batch.cell(index, 2).ty,
            ));
        }
        0
    })
    .unwrap();
    assert_eq!(kinds[0].0, CellKind::Boolean);
    assert_eq!(kinds[0].1, 1);
    assert_eq!(kinds[0].2, CELL_INT);
    assert_eq!(kinds[0].3, 42);
    assert_eq!(kinds[0].4, ferrum_excel::CELL_FLOAT);
    assert_eq!(kinds[1].3, 9_007_199_254_740_992);
}

#[test]
fn unicode_inline_and_shared() {
    let path = write_book(
        "unicode",
        "Data",
        &[
            row(1, &[(0, text("Inline")), (1, text("Shared"))]),
            row(2, &[(0, inline("café 你好")), (1, shared("🦀"))]),
        ],
    );
    let columns = ["Inline", "Shared"];
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        assert_eq!(batch.text(batch.cell(0, 0)).unwrap(), "café 你好");
        assert_eq!(batch.text(batch.cell(0, 1)).unwrap(), "🦀");
        0
    })
    .unwrap();
}

#[test]
fn batches_honor_row_and_byte_limits_without_empty_batches() {
    let mut rows = vec![row(1, &[(0, text("V"))])];
    for n in 1..=5 {
        rows.push(row(n + 1, &[(0, inline(&format!("value-{n:02}")))]));
    }
    let path = write_book("batches", "Data", &rows);
    let columns = ["V"];
    let mut sizes = Vec::new();
    scan_path(
        path.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 2,
            max_bytes: 1024 * 1024,
            cancel: None,
        },
        |batch| {
            assert!(!batch.source_rows.is_empty());
            sizes.push(batch.source_rows.len());
            0
        },
    )
    .unwrap();
    assert_eq!(sizes, vec![2, 2, 1]);

    let mut flushed = Vec::new();
    scan_path(
        path.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 100,
            max_bytes: 36 + 8 + 36 + 8,
            cancel: None,
        },
        |batch| {
            flushed.push(batch.source_rows.len());
            0
        },
    )
    .unwrap();
    assert!(flushed.iter().all(|size| *size >= 1));
    assert!(flushed.len() > 1);
}

#[test]
fn oversized_row_is_rejected() {
    let path = write_book(
        "huge",
        "Data",
        &[
            row(1, &[(0, text("V"))]),
            row(2, &[(0, inline("0123456789abcdef"))]),
        ],
    );
    let columns = ["V"];
    let error = scan_path(
        path.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 10,
            max_bytes: 40,
            cancel: None,
        },
        |_| 0,
    )
    .unwrap_err();
    assert_eq!(error.code, ERROR_OVERSIZED_ROW);
    assert!(error.message.contains("row 2"), "{}", error.message);
}

#[test]
fn header_errors_are_specific() {
    let path = write_book(
        "headers",
        "Data",
        &[
            row(1, &[(0, text("A")), (2, text("A"))]),
            row(2, &[(0, text("x"))]),
        ],
    );
    let missing = ["Nope"];
    assert_eq!(
        scan_path(path.as_path(), opts("Data", &missing, None), |_| 0)
            .unwrap_err()
            .code,
        ERROR_HEADER_NOT_FOUND
    );
    let ambiguous = ["A"];
    assert_eq!(
        scan_path(path.as_path(), opts("Data", &ambiguous, None), |_| 0)
            .unwrap_err()
            .code,
        ERROR_AMBIGUOUS_HEADER
    );
    let duplicate = ["A", "A"];
    assert_eq!(
        scan_path(path.as_path(), opts("Other", &duplicate, None), |_| 0)
            .unwrap_err()
            .code,
        ERROR_DUPLICATE_NAME
    );
    let empty = [""];
    assert_eq!(
        scan_path(path.as_path(), opts("Data", &empty, None), |_| 0)
            .unwrap_err()
            .code,
        ERROR_EMPTY_NAME
    );
    assert_eq!(
        scan_path(path.as_path(), opts("Missing", &ambiguous, None), |_| 0)
            .unwrap_err()
            .code,
        ERROR_SHEET_NOT_FOUND
    );
}

#[test]
fn formulas_and_dates_are_unsupported() {
    let path = write_book(
        "special",
        "Data",
        &[
            row(
                1,
                &[
                    (0, text("Formula")),
                    (1, text("Bare")),
                    (2, text("Date")),
                    (3, text("Ok")),
                ],
            ),
            row(2, &[(0, formula("1+1", Some("2"))), (3, text("keep"))]),
        ],
    );
    let columns = ["Formula"];
    let error = scan_path(path.as_path(), opts("Data", &columns, None), |_| 0).unwrap_err();
    assert_eq!(error.code, ERROR_UNSUPPORTED);
    assert!(error.message.contains("formula"), "{}", error.message);
    assert!(error.message.contains("Data!A2"), "{}", error.message);

    let bare = write_book(
        "bare",
        "Data",
        &[
            row(1, &[(0, text("Bare"))]),
            row(2, &[(0, formula("1+1", None))]),
        ],
    );
    let columns = ["Bare"];
    let error = scan_path(bare.as_path(), opts("Data", &columns, None), |_| 0).unwrap_err();
    assert_eq!(error.code, ERROR_UNSUPPORTED);
    assert!(!error.message.contains("0"), "{}", error.message);

    let dated = write_book(
        "dates",
        "Data",
        &[row(1, &[(0, text("Date"))]), row(2, &[(0, date(44927.0))])],
    );
    let columns = ["Date"];
    let error = scan_path(dated.as_path(), opts("Data", &columns, None), |_| 0).unwrap_err();
    assert_eq!(error.code, ERROR_UNSUPPORTED);
    assert!(error.message.contains("date"), "{}", error.message);
    assert!(error.message.contains("Data!A2"), "{}", error.message);
}

#[test]
fn formula_outside_the_projection_does_not_fail() {
    let path = write_book(
        "side",
        "Data",
        &[
            row(1, &[(0, text("Keep")), (1, text("Other"))]),
            row(2, &[(0, text("ok")), (1, formula("1+1", Some("2")))]),
        ],
    );
    let columns = ["Keep"];
    scan_path(path.as_path(), opts("Data", &columns, None), |batch| {
        assert_eq!(batch.text(batch.cell(0, 0)).unwrap(), "ok");
        0
    })
    .unwrap();
}

#[test]
fn malformed_file_is_reported() {
    let path = std::env::temp_dir().join(format!("ferrum-bad-{}.xlsx", unique()));
    std::fs::write(&path, b"this is not a workbook").unwrap();
    let columns = ["A"];
    let error = scan_path(path.as_path(), opts("Data", &columns, None), |_| 0).unwrap_err();
    assert_eq!(error.code, ERROR_MALFORMED);
}

#[test]
fn early_stop_and_cancellation() {
    let mut rows = vec![row(1, &[(0, text("V"))])];
    for n in 1..=5 {
        rows.push(row(n + 1, &[(0, num(n as f64))]));
    }
    let path = write_book("stop", "Data", &rows);
    let columns = ["V"];
    let mut count = 0;
    let summary = scan_path(
        path.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 1,
            max_bytes: 1024 * 1024,
            cancel: None,
        },
        |_| {
            count += 1;
            if count == 2 {
                1
            } else {
                0
            }
        },
    )
    .unwrap();
    assert_eq!(summary.outcome, Outcome::EarlyExit);
    assert_eq!(count, 2);

    let flag = AtomicBool::new(false);
    let mut seen = 0;
    let summary = scan_path(
        path.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 1,
            max_bytes: 1024 * 1024,
            cancel: Some(&flag),
        },
        |_| {
            seen += 1;
            flag.store(true, Ordering::Release);
            0
        },
    )
    .unwrap();
    assert_eq!(summary.outcome, Outcome::Cancelled);
    assert_eq!(seen, 1);

    let short = write_book(
        "cancel-eof",
        "Data",
        &[
            row(1, &[(0, text("V"))]),
            row(2, &[(0, text("a"))]),
            row(3, &[(0, text("b"))]),
        ],
    );
    let flag = AtomicBool::new(false);
    let mut short_seen = 0;
    let summary = scan_path(
        short.as_path(),
        ScanOptions {
            sheet: "Data",
            columns: &columns,
            filter_column: None,
            filter_min: 0,
            max_rows: 1,
            max_bytes: 1024 * 1024,
            cancel: Some(&flag),
        },
        |_| {
            short_seen += 1;
            flag.store(true, Ordering::Release);
            0
        },
    )
    .unwrap();
    assert_eq!(summary.outcome, Outcome::Cancelled);
    assert_eq!(short_seen, 1);
}

#[test]
fn simultaneous_scans_are_isolated() {
    let left = write_book(
        "left",
        "Data",
        &[row(1, &[(0, text("V"))]), row(2, &[(0, text("L"))])],
    );
    let right = write_book(
        "right",
        "Data",
        &[row(1, &[(0, text("V"))]), row(2, &[(0, text("R"))])],
    );
    let left_path = Arc::new(left);
    let right_path = Arc::new(right);
    let a = std::thread::spawn({
        let path = Arc::clone(&left_path);
        move || read_only(&path, "L")
    });
    let b = std::thread::spawn({
        let path = Arc::clone(&right_path);
        move || read_only(&path, "R")
    });
    assert_eq!(a.join().unwrap(), "L");
    assert_eq!(b.join().unwrap(), "R");
}

#[test]
fn cli_reports_split_timings() {
    let path = write_book(
        "cli",
        "Policies",
        &[
            row(1, &[(0, text("PolicyId")), (1, text("PremiumCents"))]),
            row(2, &[(0, text("P000001")), (1, num(50))]),
            row(3, &[(0, text("P000002")), (1, num(150))]),
        ],
    );
    let exe = env!("CARGO_BIN_EXE_ferrum-excel");
    let output = std::process::Command::new(exe)
        .args([
            "--path",
            path.to_str().unwrap(),
            "--sheet",
            "Policies",
            "--columns",
            "PolicyId,PremiumCents",
            "--at-least",
            "PremiumCents=100",
            "--sum-column",
            "PremiumCents",
        ])
        .output()
        .unwrap();
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let text = String::from_utf8(output.stdout).unwrap();
    assert!(text.contains("open_us "), "{text}");
    assert!(text.contains("scan_us "), "{text}");
    assert!(text.contains("batch_prep_us "), "{text}");
    assert!(text.contains("accepted_rows 1"), "{text}");
    assert!(text.contains("sum 150"), "{text}");
    assert!(text.contains("first P000002"), "{text}");
}

fn read_only(path: &Path, expected: &str) -> String {
    let columns = ["V"];
    let mut value = String::new();
    scan_path(path, opts("Data", &columns, None), |batch| {
        value = batch.text(batch.cell(0, 0)).unwrap().to_owned();
        0
    })
    .unwrap();
    assert_eq!(value, expected);
    value
}

fn opts<'a>(
    sheet: &'a str,
    columns: &'a [&'a str],
    filter: Option<(&'a str, i64)>,
) -> ScanOptions<'a> {
    ScanOptions {
        sheet,
        columns,
        filter_column: filter.map(|item| item.0),
        filter_min: filter.map(|item| item.1).unwrap_or(0),
        max_rows: 1024,
        max_bytes: 1024 * 1024,
        cancel: None,
    }
}

fn kind_text(batch: &ferrum_excel::PreparedBatch<'_>, row: usize, column: usize) -> Option<String> {
    let cell = batch.cell(row, column);
    if cell.ty == CELL_STRING {
        Some(batch.text(cell).unwrap().to_owned())
    } else {
        None
    }
}

struct Cell {
    column: u32,
    kind: Kind,
}

enum Kind {
    Inline(String),
    Shared(String),
    Number(f64),
    Bool(bool),
    Formula {
        formula: String,
        cached: Option<String>,
    },
    Date(f64),
}

fn text(value: &str) -> (u32, Kind) {
    (0, Kind::Inline(value.to_owned()))
}

fn inline(value: &str) -> (u32, Kind) {
    (0, Kind::Inline(value.to_owned()))
}

fn shared(value: &str) -> (u32, Kind) {
    (0, Kind::Shared(value.to_owned()))
}

fn num(value: impl Into<f64>) -> (u32, Kind) {
    let value = value.into();
    (0, Kind::Number(value))
}

fn num_f(value: f64) -> (u32, Kind) {
    (0, Kind::Number(value))
}

fn boolean(value: bool) -> (u32, Kind) {
    (0, Kind::Bool(value))
}

fn formula(formula: &str, cached: Option<&str>) -> (u32, Kind) {
    (
        0,
        Kind::Formula {
            formula: formula.to_owned(),
            cached: cached.map(str::to_owned),
        },
    )
}

fn date(serial: f64) -> (u32, Kind) {
    (0, Kind::Date(serial))
}

fn row(number: u32, cells: &[(u32, (u32, Kind))]) -> (u32, Vec<Cell>) {
    let _ = number;
    (
        number,
        cells
            .iter()
            .map(|(column, (_, kind))| Cell {
                column: *column,
                kind: clone_kind(kind),
            })
            .collect(),
    )
}

fn clone_kind(kind: &Kind) -> Kind {
    match kind {
        Kind::Inline(value) => Kind::Inline(value.clone()),
        Kind::Shared(value) => Kind::Shared(value.clone()),
        Kind::Number(value) => Kind::Number(*value),
        Kind::Bool(value) => Kind::Bool(*value),
        Kind::Formula { formula, cached } => Kind::Formula {
            formula: formula.clone(),
            cached: cached.clone(),
        },
        Kind::Date(value) => Kind::Date(*value),
    }
}

fn write_book(name: &str, sheet: &str, rows: &[(u32, Vec<Cell>)]) -> PathBuf {
    // The helpers above pack (column, (dummy, kind)). Rebuild from the row() output.
    let _ = (name, sheet, rows);
    let path = std::env::temp_dir().join(format!("ferrum-{name}-{}.xlsx", unique()));
    let mut shared = Vec::new();
    for (_, cells) in rows {
        for cell in cells {
            if let Kind::Shared(value) = &cell.kind {
                if !shared.iter().any(|existing: &String| existing == value) {
                    shared.push(value.clone());
                }
            }
        }
    }
    let file = File::create(&path).unwrap();
    let mut zip = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    put(
        &mut zip,
        &options,
        "[Content_Types].xml",
        content_types(true),
    );
    put(&mut zip, &options, "_rels/.rels", root_rels());
    put(
        &mut zip,
        &options,
        "xl/workbook.xml",
        workbook_xml(sheet, false),
    );
    put(
        &mut zip,
        &options,
        "xl/_rels/workbook.xml.rels",
        workbook_rels(true),
    );
    put(&mut zip, &options, "xl/styles.xml", styles_xml(true));
    put(
        &mut zip,
        &options,
        "xl/sharedStrings.xml",
        shared_xml(&shared),
    );
    put(
        &mut zip,
        &options,
        "xl/worksheets/sheet1.xml",
        sheet_xml(rows, &shared),
    );
    zip.finish().unwrap();
    path
}

fn put(zip: &mut ZipWriter<File>, options: &SimpleFileOptions, name: &str, body: String) {
    zip.start_file(name, *options).unwrap();
    zip.write_all(body.as_bytes()).unwrap();
}

fn sheet_xml(rows: &[(u32, Vec<Cell>)], shared: &[String]) -> String {
    let mut body = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
    );
    for (number, cells) in rows {
        body.push_str(&format!(r#"<row r="{number}">"#));
        for cell in cells {
            let reference = format!("{}{number}", column_letter(cell.column));
            match &cell.kind {
                Kind::Inline(value) => {
                    body.push_str(&format!(
                        r#"<c r="{reference}" t="inlineStr"><is><t xml:space="preserve">{}</t></is></c>"#,
                        escape(value)
                    ));
                }
                Kind::Shared(value) => {
                    let index = shared.iter().position(|item| item == value).unwrap();
                    body.push_str(&format!(r#"<c r="{reference}" t="s"><v>{index}</v></c>"#));
                }
                Kind::Number(value) => {
                    body.push_str(&format!(r#"<c r="{reference}"><v>{value}</v></c>"#));
                }
                Kind::Bool(value) => {
                    body.push_str(&format!(
                        r#"<c r="{reference}" t="b"><v>{}</v></c>"#,
                        u8::from(*value)
                    ));
                }
                Kind::Formula { formula, cached } => {
                    body.push_str(&format!(r#"<c r="{reference}"><f>{}</f>"#, escape(formula)));
                    if let Some(cached) = cached {
                        body.push_str(&format!("<v>{}</v>", escape(cached)));
                    }
                    body.push_str("</c>");
                }
                Kind::Date(value) => {
                    body.push_str(&format!(r#"<c r="{reference}" s="1"><v>{value}</v></c>"#));
                }
            }
        }
        body.push_str("</row>");
    }
    body.push_str("</sheetData></worksheet>");
    body
}

fn shared_xml(shared: &[String]) -> String {
    let mut body = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{}" uniqueCount="{}">"#,
        shared.len(),
        shared.len()
    );
    for value in shared {
        body.push_str(&format!(
            r#"<si><t xml:space="preserve">{}</t></si>"#,
            escape(value)
        ));
    }
    body.push_str("</sst>");
    body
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
    String::from_utf8(bytes).unwrap()
}

fn escape(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn unique() -> u64 {
    use std::sync::atomic::{AtomicU64, Ordering};
    static NEXT: AtomicU64 = AtomicU64::new(1);
    NEXT.fetch_add(1, Ordering::Relaxed)
}

fn content_types(shared: bool) -> String {
    let shared = if shared {
        r#"<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#
    } else {
        ""
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>{shared}</Types>"#
    )
}

fn root_rels() -> String {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#.to_owned()
}

fn workbook_xml(sheet: &str, date1904: bool) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="{}"/><sheets><sheet name="{}" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        if date1904 { "1" } else { "0" },
        escape(sheet)
    )
}

fn workbook_rels(shared: bool) -> String {
    let shared = if shared {
        r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>"#
    } else {
        ""
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>{shared}</Relationships>"#
    )
}

fn styles_xml(date: bool) -> String {
    let count = if date { 2 } else { 1 };
    let extra = if date {
        r#"<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#
    } else {
        ""
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="{count}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{extra}</cellXfs></styleSheet>"#
    )
}
