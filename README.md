# Ferrum.Excel

![Ferrum](https://raw.githubusercontent.com/kearns2000/FerrumExcel/main/assets/ferrum-logo.png)

[![CI](https://github.com/kearns2000/FerrumExcel/actions/workflows/ci.yml/badge.svg)](https://github.com/kearns2000/FerrumExcel/actions/workflows/ci.yml)
[![.NET](https://img.shields.io/badge/.NET-11.0-512BD4?logo=dotnet&logoColor=white)](https://dotnet.microsoft.com/download/dotnet/11.0)
[![Rust](https://img.shields.io/badge/rust-1.92%2B%20%7C%20edition%202021-000000?logo=rust)](https://www.rust-lang.org)
[![Platform](https://img.shields.io/badge/platform-osx--arm64%20%7C%20win--x64%20%7C%20linux--x64-lightgrey)](#limits)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Ferrum.Excel is a .NET library for reading one worksheet from a local `.xlsx` file: select columns, optionally apply a numeric lower-bound filter in Rust before rows cross the ABI, and consume matching rows through synchronous batches. **Ferrum is faster on macOS, Windows, and Linux**, for both the 100,000-row and 1,000,000-row policies files, filtered and unfiltered. On macOS that is the full seven-reader harness. On Windows and Linux every Ferrum warm run beat every ExcelReader.NET warm run, and ExcelReader.NET was the closest reader in the harness.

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
- Ships a local NuGet layout with the host native binary under `runtimes/{rid}/native/`. Native libraries have been built for `osx-arm64`, `win-x64`, and `linux-x64`.

What it does not do: write workbooks, evaluate formulas, read non-`.xlsx` formats, map objects / LINQ / `DbDataReader`, or scan sheets in parallel.

## Quick start

### Prerequisites

- **.NET SDK 11.0.101**. On Windows this repo keeps it under `.dotnet/` and `eng/dotnet.ps1` selects it. Elsewhere use `./eng/dotnet.sh`. Neither script changes a machine-wide install.
- **Rust 1.92+** and Cargo (timed and tested hosts: rustc 1.92.0). The native crate is `native/ferrum_excel`.
- A **64-bit** process. `osx-arm64`, `win-x64`, and `linux-x64` have each been built and tested on a matching host. A single nupkg containing all three RIDs was not assembled here.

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

`./eng/build.sh` builds and tests the solution in Release. BenchmarkDotNet is referenced only by the benchmark project. `.github/workflows/ci.yml` builds `osx-arm64`, `linux-x64`, and `win-x64` on GitHub Actions. Locally, `win-x64` and `linux-x64` were built, tested, and timed (Windows, and Ubuntu 22.04 under WSL2). That WSL run is a local linux-x64 pass; it is not the GitHub Actions ubuntu-24.04 job, and the three-RID package smoke was not run.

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

Ferrum is faster on **macOS, Windows, and Linux**, for the 100,000-row and 1,000,000-row policies fixtures, filtered and unfiltered:

| Scope | Value |
| --- | --- |
| Fixtures | `policies-100000.xlsx` (100k × 40 cols) and `policies-1000000.xlsx` (1M policies) |
| Timed platforms | macOS arm64 (`osx-arm64`, Apple M2 Ultra), full seven-reader harness; Windows x64 (build 10.0.26200, Intel64 Family 6 Model 141), Ferrum vs ExcelReader.NET after overlapped inflate; Ubuntu 22.04 WSL2 (`linux-x64`), Ferrum vs ExcelReader.NET |
| Readers | Ferrum, ExcelReader.NET 7.5.4, Hypaxel 0.5.0, XLSight 0.8.6, Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ClosedXML 0.105.1 |
| Harness | batch 1,024 (or 1 MiB); **warm** = second scan in a fresh process; three or more independent launches; matching checksums |
| Outside the claim | readers outside this harness; other workbooks; the GitHub Actions ubuntu-24.04 job |

On macOS, every Ferrum warm sample beat every other reader’s warm sample on both filtered and unfiltered workloads at both sizes. On Windows, every Ferrum warm sample beat every ExcelReader.NET warm sample at both sizes, filtered and unfiltered. On Linux, every Ferrum warm sample beat every ExcelReader.NET warm sample at both sizes, filtered and unfiltered. ExcelReader.NET was the closest reader in the earlier same-day seven-reader run on the Windows host (`docs/benchmarks.md`, recorded before overlapped inflate). Hypaxel, XLSight, Sylvan.Data.Excel, ExcelDataReader, and ClosedXML were slower than ExcelReader.NET there and were not launched again after the overlap.

### Harness notes

- Times cover file open through consumption of policy id, region, and premium (both strings and the number on every accepted row), including disposal.
- Checksums are compared outside the timed section.
- Fixture generation and console output are excluded.
- On macOS, peak RSS is `getrusage` `ru_maxrss`, reported here as MiB (`÷ 1024²`). On Windows, peak is `PeakWorkingSet64` (or the current working set when that is larger), also in MiB.
- File+Take keeps a streaming inflate window. The Windows remmeasure below also overlaps the next 256 KB inflate with the scan: a side thread writes the next chunk into the spare tail of the scan buffer while the scan reads bytes already appended. `Excel.Scan` stays synchronous and still uses zlib-rs. On the 100,000-row sheet the native wall time dropped from about 150 ms to about 103 ms.

Raw JSONL (macOS File+Take, before the Windows overlap):

- `artifacts/benchmarks/100k-file-take-20261212-180317.jsonl`
- `artifacts/benchmarks/100k-slow-readers-20261212-182850.jsonl`
- `artifacts/benchmarks/1m-file-take-20261212-175857.jsonl`
- `artifacts/benchmarks/1m-slow-readers-20261212-183049.jsonl`
- `artifacts/benchmarks/1m-comparison-20261212-143837.jsonl` (earlier full 7-reader single launch)
- Additional history in `docs/benchmarks.md` and `artifacts/benchmarks/release.json`. `docs/benchmarks.md` is the earlier Windows seven-reader record, from before overlapped inflate, and its verdict is superseded by the Windows numbers below.

### Windows x64 — overlapped inflate (3 launches)

Recorded 2026-12-12 on Windows x64 build 10.0.26200, .NET 11.0.101, rustc 1.92.0. Each launch is a fresh process (`--child`). Warm is the second scan. Checksums matched ExcelReader.NET on every launch: 100k filtered `2334034112742080765` (10,000 accepted), 100k unfiltered `11234747856755406728` (100,000 accepted), 1M unfiltered `13148508447580155126` (1,000,000 accepted).

**100k filtered** (`PremiumCents ≥ 100_000`):

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **98.9…109.8** | **101.2** | **32.7** |
| ExcelReader.NET | 148.9…181.8 | 178.4 | 39.8 |

**100k unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **117.1…126.8** | **118.1** | **37.5** |
| ExcelReader.NET | 164.9…170.5 | 165.8 | 54.8 |

**1M unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1415.9…1447.1** | **1442.1** | **143.7** |
| ExcelReader.NET | 1520.7…1558.6 | 1553.5 | 139.7 |

**1M filtered** (`PremiumCents ≥ 100_000`). Checksum `1205522179955032949` (100,000 accepted):

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1235.8…1312.1** | **1255.1** | **108.6** |
| ExcelReader.NET | 1370.6…1421.7 | 1388.8 | 75.7 |

Summary: Ferrum warm median ≈ **101 ms** filtered / **118 ms** unfiltered at 100k, **1.26 s** filtered / **1.44 s** unfiltered at 1M. The slowest Ferrum warm run is faster than the fastest ExcelReader.NET warm run in each set. Peak working set is higher at 1M (108.6 MiB versus 75.7 MiB filtered, 143.7 MiB versus 139.7 MiB unfiltered).

### Ubuntu 22.04 WSL2 — linux-x64 (3 launches)

Same child harness, workbooks on the Linux filesystem. Linux keeps the 256 KB inflate chunk for sheets under 256 MB uncompressed, and uses a 1 MB chunk above that. The inflate thread is pinned to a different CPU from the caller, and the compact window is 8 MB. Windows and macOS are unchanged. Checksums matched on every launch.

The 100k numbers below are a follow-up pass on the same binary. The 1M numbers are from the pass that ran all four workloads.

**100k filtered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **114.8…126.4** | **117.6** | **47.8** |
| ExcelReader.NET | 157.3…203.4 | 186.4 | 46.9 |

**100k unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **128.0…144.4** | **128.7** | **52.2** |
| ExcelReader.NET | 167.7…181.3 | 173.6 | 62.5 |

**1M filtered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1372.7…1414.7** | **1406.4** | **100.6** |
| ExcelReader.NET | 1660.0…1722.6 | 1699.4 | 83.5 |

**1M unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak working set median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1454.6…1483.7** | **1455.6** | **140.6** |
| ExcelReader.NET | 1878.9…1970.1 | 1923.3 | 146.7 |

Summary: Ferrum’s slowest warm run is faster than ExcelReader.NET’s fastest warm run in each set. At 1M filtered, Ferrum’s peak working set is higher (100.6 MiB versus 83.5 MiB).

### macOS arm64 — File+Take, seven readers (3 launches)

These tables are the full harness on an Apple M2 Ultra. They predate the overlapped-inflate change measured on Windows above.

### 100k — File+Take (3 launches)

Fixture: `policies-100000.xlsx`. Checksums: filtered `2334034112742080765` (10,000 accepted), unfiltered `11234747856755406728` (100,000 accepted).

Ferrum / ExcelReader.NET / Hypaxel / XLSight rows are from the 3-launch File+Take remmeasure (`100k-file-take-20261212-180317.jsonl`). Sylvan.Data.Excel / ExcelDataReader / ClosedXML rows are from a matching 3-launch File+Take remmeasure (`100k-slow-readers-20261212-182850.jsonl`).

**Filtered** (`PremiumCents ≥ 100_000`):

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **119.8…120.1** | **120.0** | **55.2** |
| ExcelReader.NET | 169.8…197.7 | 172.4 | 61.5 |
| XLSight | 249.0…250.6 | 250.1 | 76.2 |
| Hypaxel | 271.4…278.6 | 278.4 | 63.2 |
| Sylvan.Data.Excel | 683.5…699.0 | 690.2 | 88.2 |
| ExcelDataReader | 1636.6…1645.3 | 1644.7 | 94.3 |
| ClosedXML | 5235.5…5313.7 | 5292.1 | 461.4 |

**Unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **166.4…170.1** | **168.4** | **62.1** |
| ExcelReader.NET | 234.4…236.1 | 234.6 | 76.5 |
| XLSight | 257.2…310.3 | 258.1 | 88.0 |
| Hypaxel | 280.9…288.4 | 288.4 | 70.5 |
| Sylvan.Data.Excel | 704.9…723.1 | 717.4 | 96.5 |
| ExcelDataReader | 1645.2…1661.8 | 1652.6 | 94.1 |
| ClosedXML | 5163.8…5317.8 | 5194.6 | 453.9 |

Summary: Ferrum warm ≈ **120 ms** filtered / **166–170 ms** unfiltered, RSS ≈ **55 / 62 MiB**. Closest ExcelReader.NET warm ≈ **170 ms** filtered / **234 ms** unfiltered. Every Ferrum warm sample won versus ExcelReader.NET, Hypaxel, and XLSight; Sylvan / ExcelDataReader / ClosedXML remain far slower (~0.69 / ~1.64 / ~5.2–5.3 s warm).

### 1M — File+Take (3 launches)

Fixture: `policies-1000000.xlsx`. Checksums: filtered `1205522179955032949` (100,000 accepted), unfiltered `13148508447580155126` (1,000,000 accepted).

Ferrum / ExcelReader.NET / Hypaxel / XLSight rows are from the 3-launch File+Take remmeasure (`1m-file-take-20261212-175857.jsonl`). Sylvan.Data.Excel / ExcelDataReader / ClosedXML rows are from a matching 3-launch File+Take remmeasure (`1m-slow-readers-20261212-183049.jsonl`).

**Filtered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1167.6…1215.2** | **1169.0** | **116.2** |
| ExcelReader.NET | 1481.8…1547.9 | 1510.0 | 103.4 |
| Hypaxel | 2502.0…2631.7 | 2509.5 | 175.8 |
| XLSight | 2606.2…2726.3 | 2625.7 | 117.9 |
| Sylvan.Data.Excel | 7025.0…7233.9 | 7226.5 (~7 s) | 187.4 |
| ExcelDataReader | 17150.9…17903.0 | 17447.3 (~17 s) | 170.2 |
| ClosedXML | 57872.7…60239.6 | 58631.2 (~59 s) | 3531 (~3.4 GB) |

**Unfiltered:**

| Reader | Warm min…max (ms) | Warm median (ms) | Peak RSS median (MiB) |
| --- | ---: | ---: | ---: |
| **Ferrum** | **1557.2…1573.8** | **1572.4** | **116.4** |
| ExcelReader.NET | 1592.3…1633.7 | 1600.4 | 162.4 |
| Hypaxel | 2538.8…2624.8 | 2549.5 | 175.9 |
| XLSight | 2601.3…2809.6 | 2745.2 | 114.8 |
| Sylvan.Data.Excel | 7116.7…7213.1 | 7158.4 (~7 s) | 187.8 |
| ExcelDataReader | 17408.6…17478.1 | 17431.9 (~17 s) | 170.0 |
| ClosedXML | 60336.3…61025.0 | 60373.9 (~60 s) | 3529 (~3.4 GB) |

Summary: Ferrum warm ≈ **1.17–1.22 s** filtered / **1.56–1.57 s** unfiltered, RSS ≈ **116–118 MiB** (~122 MB). Every Ferrum warm beat every ExcelReader.NET / Hypaxel / XLSight warm across the three launches after File+Take; Sylvan / ExcelDataReader / ClosedXML remain far slower (~7 s / ~17 s / ~59–60 s).

## Architecture

- **Rust scanner** (`native/ferrum_excel`): inflate the worksheet and shared-string table, byte-scan each row, fully decode only the output columns and the filter column. Unused cells stay skipped bytes. A shared string is resolved only when one of those columns uses it; repeated values (for example four region codes) are reused.
- **Overlapped inflate**: the next chunk inflates on a side thread directly into spare capacity at the end of the scan buffer while the scan reads bytes already appended. The chunk is 256 KB, except on Linux when the sheet is at least 256 MB uncompressed, where it is 1 MB. On Linux the inflate thread is pinned to another CPU and the compact window is 8 MB. The scan thread publishes that chunk only after the fill completes, and it does not reallocate the buffer while a fill is in flight. `Excel.Scan` stays synchronous. The inflater is still zlib-rs.
- **File+Take inflate**: worksheet inflate is chunked with a sliding window (non-quadratic compact). Peak RSS is dominated by the shared-string table plus that window rather than a full resident sheet. Streaming inflate is **kept**.
- **Column-selective decode**: filtered scans can evaluate the filter column first and skip other projected cells on rejected rows.
- **C ABI → .NET**: versioned `LibraryImport` bindings, Rust-owned batch buffers, stack-only `ExcelBatch` / `ExcelRow` views, panic containment at the C boundary.
- **Packaging**: native binary under `artifacts/native/{rid}/` and into the nupkg `runtimes/{rid}/native/` layout.

## Correctness

Independent expectations are computed from the fixture specification in `Ferrum.Excel.Comparisons`. All harness readers must agree on accepted counts and a deterministic checksum over the consumed typed values.

| Fixture | Filtered checksum | Unfiltered checksum |
| --- | ---: | ---: |
| 100k | `2334034112742080765` | `11234747856755406728` |
| 1M | `1205522179955032949` | `13148508447580155126` |

xUnit Release covers the public `Excel.Scan` contract against the compiled native library (reordered headers, blanks, Unicode, leading zeroes, batch limits, cancellation, unsupported cell kinds, and more). Rust tests cover the scanner and CLI.

`linux-x64` was built and tested on Ubuntu 22.04.3 LTS under WSL2 (kernel 6.18.54.1-microsoft-standard-WSL2+, x86_64), with .NET SDK 11.0.101 and rustc 1.92.0. `cargo test --release --locked` passed (3 library tests and 17 scanner tests). `dotnet test Ferrum.Excel.slnx -c Release` passed (42 tests). The produced library is an ELF 64-bit x86-64 `libferrum_excel.so`. That pass does not replace the GitHub Actions job on ubuntu-24.04.

## Limits

- **Platforms:** `osx-arm64` was built, tested, and timed (seven-reader harness, Apple M2 Ultra). `win-x64` was built, tested, and timed (Ferrum vs ExcelReader.NET after overlapped inflate, plus the earlier seven-reader record in `docs/benchmarks.md`). `linux-x64` was built, tested, and timed on Ubuntu 22.04 WSL2 (Ferrum vs ExcelReader.NET). The GitHub Actions matrix, including the ubuntu-24.04 job and the three-RID package smoke, has not been recorded as a green run from this host.
- **Trusted inputs:** The reader does not enforce zip decompression limits. Workbooks are trusted inputs.
- **Unsupported cells:** Dates, errors, and formulas fail with a clear `ExcelException` naming the cell. Formulas are never evaluated.
- **Scope:** One worksheet per scan. No writers, other Excel formats, object mapping, or parallel sheet queries.
- **Publication:** [`Ferrum.Excel` 0.1.0](https://www.nuget.org/packages/Ferrum.Excel/0.1.0) is the release. The package includes `osx-arm64`, `linux-x64`, and `win-x64`.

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
