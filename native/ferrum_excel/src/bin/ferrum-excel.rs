use std::env;
use std::path::PathBuf;
use std::process::ExitCode;
use std::time::Instant;

use ferrum_excel::{scan_path, Outcome, ScanOptions, CELL_INT, CELL_STRING};

fn main() -> ExitCode {
    match run() {
        Ok(code) => code,
        Err(message) => {
            eprintln!("ferrum-excel: {message}");
            ExitCode::from(1)
        }
    }
}

fn run() -> Result<ExitCode, String> {
    let mut args = env::args().skip(1);
    let mut path = None;
    let mut sheet = None;
    let mut columns = None;
    let mut at_least = None;
    let mut max_rows = 1024u32;
    let mut max_bytes = 1024u32 * 1024u32;
    let mut sum_column = None;
    while let Some(arg) = args.next() {
        let mut value = || {
            args.next()
                .ok_or_else(|| format!("missing value for {arg}"))
        };
        match arg.as_str() {
            "--path" => path = Some(value()?),
            "--sheet" => sheet = Some(value()?),
            "--columns" => columns = Some(value()?),
            "--at-least" => at_least = Some(value()?),
            "--max-rows" => {
                max_rows = value()?
                    .parse()
                    .map_err(|_| "max-rows is not an integer".to_owned())?
            }
            "--max-bytes" => {
                max_bytes = value()?
                    .parse()
                    .map_err(|_| "max-bytes is not an integer".to_owned())?
            }
            "--sum-column" => sum_column = Some(value()?),
            "--help" | "-h" => {
                println!(
                    "usage: ferrum-excel --path FILE --sheet NAME --columns A,B,C [--at-least Column=100000] [--sum-column Column] [--max-rows N] [--max-bytes N]"
                );
                return Ok(ExitCode::SUCCESS);
            }
            other => return Err(format!("unknown argument {other}")),
        }
    }

    let path = path.ok_or("missing --path")?;
    let sheet = sheet.ok_or("missing --sheet")?;
    let columns_text = columns.ok_or("missing --columns")?;
    let columns: Vec<&str> = columns_text
        .split(',')
        .filter(|part| !part.is_empty())
        .collect();
    let (filter_column, filter_min) = match at_least.as_deref() {
        None => (None, 0),
        Some(text) => {
            let (name, raw) = text
                .split_once('=')
                .ok_or("expected --at-least Column=value")?;
            let minimum = raw
                .parse::<i64>()
                .map_err(|_| format!("filter threshold '{raw}' is not an integer"))?;
            (Some(name), minimum)
        }
    };

    let mut sum = 0i64;
    let mut first = None;
    let mut last = None;
    let sum_index = sum_column
        .as_ref()
        .and_then(|name| columns.iter().position(|column| column == name));
    if sum_column.is_some() && sum_index.is_none() {
        return Err("--sum-column must be one of --columns".to_owned());
    }
    let started = Instant::now();
    let summary = scan_path(
        PathBuf::from(&path).as_path(),
        ScanOptions {
            sheet: &sheet,
            columns: &columns,
            filter_column,
            filter_min,
            max_rows,
            max_bytes,
            cancel: None,
        },
        |batch| {
            for row in 0..batch.source_rows.len() {
                if let Some(index) = sum_index {
                    let cell = batch.cell(row, index);
                    if cell.ty == CELL_INT {
                        sum += cell.int_value;
                    }
                }
                let id = batch.cell(row, 0);
                if id.ty == CELL_STRING {
                    if let Ok(text) = batch.text(id) {
                        if first.is_none() {
                            first = Some(text.to_owned());
                        }
                        last = Some(text.to_owned());
                    }
                }
            }
            0
        },
    )
    .map_err(|error| error.message)?;

    if summary.outcome == Outcome::Cancelled {
        return Err("cancelled".to_owned());
    }
    let timings = summary.timings;
    println!("open_us {}", timings.open.as_micros());
    println!("inflate_us {}", timings.inflate.as_micros());
    println!("scan_us {}", timings.scan.as_micros());
    println!("batch_prep_us {}", timings.batch_prep.as_micros());
    println!("input_rows {}", timings.input_rows);
    println!("accepted_rows {}", timings.accepted_rows);
    println!("batches {}", timings.batches);
    println!("wall_us {}", started.elapsed().as_micros());
    if sum_column.is_some() {
        println!("sum {sum}");
    }
    if let Some(first) = first {
        println!("first {first}");
    }
    if let Some(last) = last {
        println!("last {last}");
    }
    Ok(ExitCode::SUCCESS)
}
