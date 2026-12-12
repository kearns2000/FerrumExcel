# Ferrum.Excel

[![CI](https://github.com/kearns2000/FerrumExcel/actions/workflows/ci.yml/badge.svg)](https://github.com/kearns2000/FerrumExcel/actions/workflows/ci.yml)
[![.NET](https://img.shields.io/badge/.NET-11.0-512BD4?logo=dotnet&logoColor=white)](https://dotnet.microsoft.com/download/dotnet/11.0)
[![Rust](https://img.shields.io/badge/rust-1.92%2B%20%7C%20edition%202021-000000?logo=rust)](https://www.rust-lang.org)
[![Platform](https://img.shields.io/badge/platform-osx--arm64-lightgrey)](#limits)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Ferrum.Excel is a .NET library for reading one worksheet from a local `.xlsx` file: select columns, optionally apply a numeric lower-bound filter in Rust before rows cross the ABI, and consume matching rows through synchronous batches. On this repo’s release harness, **Ferrum is the fastest .NET Excel reader among the readers measured below** for the 100,000-row and 1,000,000-row policies fixtures, on macOS arm64 (`osx-arm64`) on an Apple M2 Ultra. linux-x64 and win-x64 were not built or timed here. The claim is scoped to those fixtures, that platform, and the readers listed in the harness.

```csharp
using Ferrum.Excel;

long count = 0;
long totalCents = 0;

Excel.Scan(
    path: "policies.xlsx",
    sheet: "Policies",
    columns: ["PolicyId", "Region", "PremiumCents"],
    filter: ExcelFilter.AtLeast("PremiumCents", 100_000),
    onBatch: batch =>
    {
        foreach (var row in batch)
        {
            count++;
            totalCents += row.GetInt64(2);
        }
    });

Console.WriteLine($"{count} policies, {totalCents} cents");
```

## Features

What `Excel.Scan` does:

- Reads one local `.xlsx` file and one named worksheet.
- Projects an ordered column list; the optional filter column need not appear in `columns`.
- Applies `ExcelFilter.AtLeast` in the native scanner before transferring accepted rows.
- Delivers results through a synchronous `onBatch` callback (default batch: 1,024 accepted rows or 1 MiB, whichever comes first).
- Supports cooperative early exit (`batch.Stop()`), `CancellationToken`, and typed cell accessors (`GetString` / `GetUtf8`, `GetInt64`, `GetDouble`, null checks).
- Keeps text as text (including leading zeroes); converts numbers to `Int64` only when finite, integral, and within ±2⁵³.
- Skips completely empty source rows; blanks in present rows stay null.
- Ships a local NuGet layout with the host native binary under `runtimes/{rid}/native/` (this machine: `osx-arm64` only).

What it does not do: write workbooks, evaluate formulas, read non-`.xlsx` formats, map objects / LINQ / `DbDataReader`, or scan sheets in parallel.

## Quick start

### Prerequisites

- **.NET SDK 11.0.101** — this repo keeps it under `.dotnet/` and does not change the machine-wide install. Use `./eng/dotnet.sh` so the sandbox / host picks that SDK.
- **Rust 1.92+** and Cargo (this machine: rustc 1.92.0, host `aarch64-apple-darwin`). The native crate is `native/ferrum_excel`.
- A **64-bit** process. The locally built package contains **`osx-arm64` only**, because that is the host that was built and tested.

### Build, test, pack

```bash
./eng/dotnet.sh build Ferrum.Excel.slnx -c Release
cargo test --manifest-path native/ferrum_excel/Cargo.toml
./eng/dotnet.sh test tests/Ferrum.Excel.Tests -c Release
./eng/dotnet.sh run --project samples/Ferrum.Excel.Sample -c Release -- /path/to/policies.xlsx
./eng/dotnet.sh run --project benchmarks/Ferrum.Excel.Benchmarks -c Release -- --rows 1000
./eng/dotnet.sh run --project benchmarks/Ferrum.Excel.Benchmarks -c Release -- --release
./eng/dotnet.sh pack src/Ferrum.Excel/Ferrum.Excel.csproj -c Release -o artifacts/packages
```

`./eng/build.sh` builds and tests the solution in Release. BenchmarkDotNet is referenced only by the benchmark project. The workflow at `.github/workflows/ci.yml` builds `osx-arm64`, `linux-x64`, and `win-x64` when run on GitHub Actions; those linux/win paths were not executed on this development host.

## Usage

There is an unfiltered overload, an `ExcelScanSettings` argument, and a `CancellationToken`.

```csharp
Excel.Scan(
    path: path,
    sheet: "Policies",
    columns: ["PolicyId", "Region", "PremiumCents"],
    filter: ExcelFilter.AtLeast("PremiumCents", 100_000),
    settings: ExcelScanSettings.Default, // 1024 rows or 1 MiB
    onBatch: batch =>
    {
        foreach (var row in batch)
        {
            // Source rows are one-based; projected ordinals are zero-based.
            _ = row.RowNumber;
            _ = row.GetString(0);
            _ = row.GetString(1);
            _ = row.GetInt64(2);
        }
        // batch.Stop(); // finish after this callback
    },
    cancellationToken: CancellationToken.None);
```

### Callbacks and lifetimes

`Excel.Scan` invokes `onBatch` on the calling thread, once per non-empty batch. `ExcelBatch` and `ExcelRow` are valid only until that callback returns. `GetUtf8` is a span into the batch buffer and dies with the callback. `GetString` and `ExcelRow.Copy` allocate owned values that remain valid after later batches and after the scan returns.

`batch.Stop()` finishes the current callback and does not deliver another batch. An exception thrown from the callback is rethrown after the native scan has cleaned up. A cancelled token throws `OperationCanceledException` and is distinct from `Stop()`.

### Values and errors

Text stays text. A number becomes `Int64` only when it is finite, integral, and its absolute value is at most 2⁵³. Larger integrals and fractions are floating-point. `GetInt64` does not accept floats. `GetDouble` accepts floats and widens integers. Blank cells are null. A blank filter value rejects the row. A non-numeric filter value throws `ExcelException` with the sheet and cell address.

Dates (1900 and 1904 systems), cell errors, and formulas are unsupported. The message names the kind and the cell. Cached formula results are not returned and formulas are not evaluated.

`ExcelException.Code`, `Row`, and `Column` identify the failure. Row and column are one-based when the failure is a cell, and zero otherwise.

## Performance

### Claim (scoped)

Ferrum is the fastest .NET Excel reader **among the readers measured on this repo’s release harness**, for:

| Scope | Value |
| --- | --- |
| Fixtures | `policies-100000.xlsx` (100k × 40 cols) and `policies-1000000.xlsx` (1M policies) |
| Platform | macOS arm64 (`osx-arm64`), Apple M2 Ultra |
| Readers | Ferrum, ExcelReader.NET 7.5.4, Hypaxel 0.5.0, XLSight 0.8.6, Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ClosedXML 0.105.1 |
| Harness | batch 1,024 (or 1 MiB); **warm** = second scan in a fresh process; several independent launches; matching checksums; File+Take streaming inflate kept |
| Not claimed | linux-x64 / win-x64 (not built or timed here); readers outside this harness; other workbooks |

Every Ferrum warm sample beat every ExcelReader.NET, Hypaxel, and XLSight warm sample on both filtered and unfiltered workloads in the File+Take remmeasures below. Closest competitor remains ExcelReader.NET.

### Harness notes

- Times cover file open through consumption of policy id, region, and premium (both strings and the number on every accepted row), including disposal.
- Checksums are compared outside the timed section.
- Fixture generation and console output are excluded.
- Peak RSS is `getrusage` `ru_maxrss` (bytes on macOS), reported here as MiB (`÷ 1024²`).
- File+Take keeps a streaming inflate window instead of retaining the full decompressed sheet.

Raw JSONL:

- `artifacts/benchmarks/100k-file-take-20261212-180317.jsonl`
- `artifacts/benchmarks/1m-file-take-20261212-175857.jsonl`
- `artifacts/benchmarks/1m-comparison-20261212-143837.jsonl` (earlier full 7-reader single launch)
- Additional history in `docs/benchmarks.md` and `artifacts/benchmarks/release.json`

### 100k — File+Take (3 launches)

Fixture: `policies-100000.xlsx`. Checksums: filtered `2334034112742080765` (10,000 accepted), unfiltered `11234747856755406728` (100,000 accepted).

Ferrum / ExcelReader.NET / Hypaxel / XLSight rows are from the 3-launch File+Take remmeasure (`100k-file-take-20261212-180317.jsonl`). Sylvan.Data.Excel / ExcelDataReader / ClosedXML were skipped in that remmeasure (far slower); their warm median and peak RSS below are the measured numbers from the earlier full release harness (`release.json` / `docs/benchmarks.md`, 5 launches, 2026-12-12 12:15 UTC), labeled **not rerun**.

**Filtered** (`PremiumCents ≥ 100_000`):

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **119.8…120.1** | **120.0** | **55.2** |
| ExcelReader.NET | 169.8…197.7 | 172.4 | 61.5 |
| XLSight | 249.0…250.6 | 250.1 | 76.2 |
| Hypaxel | 271.4…278.6 | 278.4 | 63.2 |
| Sylvan.Data.Excel | not rerun (from release.json) | 680 | 88 |
| ExcelDataReader | not rerun (from release.json) | 1632 | 94 |
| ClosedXML | not rerun (from release.json) | 5144 | 455 |

**Unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **166.4…170.1** | **168.4** | **62.1** |
| ExcelReader.NET | 234.4…236.1 | 234.6 | 76.5 |
| XLSight | 257.2…310.3 | 258.1 | 88.0 |
| Hypaxel | 280.9…288.4 | 288.4 | 70.5 |
| Sylvan.Data.Excel | not rerun (from release.json) | 698 | 97 |
| ExcelDataReader | not rerun (from release.json) | 1633 | 94 |
| ClosedXML | not rerun (from release.json) | 5091 | 460 |

Summary: Ferrum warm ≈ **120 ms** filtered / **166–170 ms** unfiltered, RSS ≈ **55 / 62 MiB**. Closest ExcelReader.NET warm ≈ **170 ms** filtered / **234 ms** unfiltered. Every Ferrum warm sample won versus ExcelReader.NET, Hypaxel, and XLSight; Sylvan / ExcelDataReader / ClosedXML remain far slower on the earlier full-run medians.

### 1M — File+Take (3 launches)

Fixture: `policies-1000000.xlsx`. Checksums: filtered `1205522179955032949` (100,000 accepted), unfiltered `13148508447580155126` (1,000,000 accepted).

Ferrum / ExcelReader.NET / Hypaxel / XLSight rows are from the 3-launch File+Take remmeasure (`1m-file-take-20261212-175857.jsonl`). Sylvan.Data.Excel / ExcelDataReader / ClosedXML were skipped in that remmeasure; their warm times and peak RSS below are the measured numbers from the earlier full 7-reader single launch (`1m-comparison-20261212-143837.jsonl`), labeled **not rerun**. (That earlier launch’s Ferrum peak RSS was higher ~285 MiB because it sits outside the File+Take peak-memory path used for the primary Ferrum / ER.NET / Hypaxel / XLSight rows.)

**Filtered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1167.6…1215.2** | **1169.0** | **116.2** |
| ExcelReader.NET | 1481.8…1547.9 | 1510.0 | 103.4 |
| Hypaxel | 2502.0…2631.7 | 2509.5 | 175.8 |
| XLSight | 2606.2…2726.3 | 2625.7 | 117.9 |
| Sylvan.Data.Excel | not rerun (from 1m-comparison single launch) | 6968 (~7 s) | 187 |
| ExcelDataReader | not rerun (from 1m-comparison single launch) | 17311 (~17 s) | 170 |
| ClosedXML | not rerun (from 1m-comparison single launch) | 57622 (~58 s) | 3531 (~3.5 GB) |

**Unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1557.2…1573.8** | **1572.4** | **116.4** |
| ExcelReader.NET | 1592.3…1633.7 | 1600.4 | 162.4 |
| Hypaxel | 2538.8…2624.8 | 2549.5 | 175.9 |
| XLSight | 2601.3…2809.6 | 2745.2 | 114.8 |
| Sylvan.Data.Excel | not rerun (from 1m-comparison single launch) | 7115 (~7 s) | 188 |
| ExcelDataReader | not rerun (from 1m-comparison single launch) | 17293 (~17 s) | 170 |
| ClosedXML | not rerun (from 1m-comparison single launch) | 57332 (~57 s) | 3520 (~3.5 GB) |

Summary: Ferrum warm ≈ **1.17–1.22 s** filtered / **1.56–1.57 s** unfiltered, RSS ≈ **116–118 MiB** (~122 MB). Every Ferrum warm beat every ExcelReader.NET / Hypaxel / XLSight warm across the three launches after File+Take; Sylvan / ExcelDataReader / ClosedXML remain far slower on the earlier single-launch measurements (~7 s / ~17 s / ~57–58 s).

## Architecture

- **Rust scanner** (`native/ferrum_excel`): inflate the worksheet and shared-string table, byte-scan each row, fully decode only the output columns and the filter column. Unused cells stay skipped bytes. A shared string is resolved only when one of those columns uses it; repeated values (for example four region codes) are reused.
- **File+Take inflate**: worksheet inflate is chunked with a sliding window (non-quadratic compact). Peak RSS is dominated by the shared-string table plus that window rather than a full resident sheet. Streaming inflate is **kept** — warm times stayed competitive with the every-sample win bar on both fixtures.
- **Column-selective decode**: filtered scans can evaluate the filter column first and skip other projected cells on rejected rows.
- **C ABI → .NET**: versioned `LibraryImport` bindings, Rust-owned batch buffers, stack-only `ExcelBatch` / `ExcelRow` views, panic containment at the C boundary.
- **Packaging**: native binary under `artifacts/native/{rid}/` and into the nupkg `runtimes/{rid}/native/` layout.

## Correctness

Independent expectations are computed from the fixture specification (see `Ferrum.Excel-Cursor-Prompt.md`). All harness readers must agree on accepted counts and a deterministic checksum over the consumed typed values.

| Fixture | Filtered checksum | Unfiltered checksum |
| --- | ---: | ---: |
| 100k | `2334034112742080765` | `11234747856755406728` |
| 1M | `1205522179955032949` | `13148508447580155126` |

xUnit Release covers the public `Excel.Scan` contract against the compiled native library (reordered headers, blanks, Unicode, leading zeroes, batch limits, cancellation, unsupported cell kinds, and more). Rust tests cover the scanner and CLI.

## Limits

- **Platforms:** Measured and packaged here for **`osx-arm64` only**. `linux-x64` and `win-x64` CI matrix entries exist in `.github/workflows/ci.yml` but were **not** built or timed on this host. Do not treat those RIDs as verified from local numbers.
- **Trusted inputs:** The reader does not enforce zip decompression limits. Workbooks are trusted inputs.
- **Unsupported cells:** Dates, errors, and formulas fail with a clear `ExcelException` naming the cell. Formulas are never evaluated.
- **Scope:** One worksheet per scan. No writers, other Excel formats, object mapping, or parallel sheet queries.
- **Publication:** Local pack works (`Ferrum.Excel.0.1.0-alpha.1`). Publication to nuget.org is intentionally disabled / not done.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) for build and test steps. Community expectations are in [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).

## License and dependencies

Ferrum.Excel is licensed under the [MIT License](LICENSE). Copyright (c) 2026 Patrick Kearns. The shipping package also declares `PackageLicenseExpression` MIT.

Native dependencies of the scanner include the **zip** and **flate2** (`zlib-rs`) crates (MIT / zlib).

Managed readers used **only for tests and benchmarks** (not shipped in the package):

| Package | Version | Role |
| --- | --- | --- |
| ExcelReader.NET | 7.5.4 | Comparison |
| Hypaxel | 0.5.0 | Comparison |
| XLSight | 0.8.6 | Comparison |
| Sylvan.Data.Excel | 0.5.8 | Comparison |
| ExcelDataReader | 3.9.0 | Comparison |
| ClosedXML | 0.105.1 | Comparison |
| BenchmarkDotNet | 0.15.8 | Benchmark project only |

More measurement detail lives in [`docs/benchmarks.md`](docs/benchmarks.md). Session checklist: [`docs/progress.md`](docs/progress.md).
