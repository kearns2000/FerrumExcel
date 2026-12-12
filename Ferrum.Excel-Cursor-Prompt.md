# Build Ferrum.Excel

Act as the engineer implementing Ferrum.Excel in the current Cursor workspace. Create the files, run the builds, fix failures and verify the result. The deliverable is a working .NET 11 library backed by Rust, with tests, a reproducible benchmark suite, a sample app and a locally installable NuGet package.

The package C# calls is the fastest .NET Excel reader among the readers measured on this repo’s release harness (scoped to the 100,000-row policies fixture and those readers; see Current plan / `docs/benchmarks.md`). Rust does the sheet scan. The timed result is the full call from .NET, after the caller has read the strings and the number on every accepted row. Report what you measure.

## Current plan

Calamine’s streaming cell reader was the first scanner. On the 100,000-row by 40-column policies sheet it decodes all 4,000,040 cells, about 937 ms, before the filter or the three requested columns matter. ExcelReader.NET finishes the same C# consumption in about 178 ms filtered and 232 ms unfiltered. Inflating the sheet XML is about 100 ms, so the rest of the budget is a scan that decodes only the columns C# will read.

1. Scan the sheet in Rust by inflating the worksheet and the shared-string table, then byte-scanning each row. Fully decode only the output columns and the filter column. Leave the other cells as skipped bytes. Resolve a shared string only when one of those columns uses it, and reuse repeated values such as the four region codes.
2. Time that scanner on the existing 100,000-row file from the CLI before treating a C# run as the result. Filtered has to come in under 178 ms and unfiltered under 232 ms, including the copy of accepted rows.
3. Keep that scanner behind the existing `Excel.Scan` entry point, batch callback, tests, and NuGet layout. Re-run the three-launch benchmark, which reads both strings and the premium on every accepted row.
4. Add the other fast .NET readers, including Hypaxel and XLSight, to that same harness before calling the package the fastest one available. Done: the harness compares Ferrum, ExcelReader.NET, Hypaxel, XLSight, Sylvan.Data.Excel, ExcelDataReader, and ClosedXML.

The scanner slices each row at `</row>` and decodes only the requested column references. Hypaxel 0.5.0 and XLSight 0.8.6 are in the comparisons harness. On the 100,000-row policies fixture, with batch 1024, warm = the second scan in a fresh process, several independent launches, and matching checksums (`2334034112742080765` filtered, `11234747856755406728` unfiltered), every Ferrum warm sample beat every competitor warm sample on both workloads (measured on macOS arm64 / `osx-arm64`, Apple M2 Ultra). Unfiltered Ferrum warm was about 166–172 ms (ExcelReader.NET min about 235 ms). Filtered Ferrum warm was about 119 ms (ExcelReader.NET min about 170 ms). Hypaxel and XLSight were slower than ExcelReader.NET on this fixture. Streaming inflate is kept; peak RSS is about 75–83 MB. Tables are in `docs/benchmarks.md`. Ferrum is the fastest .NET Excel reader among those measured readers on that fixture and platform; linux-x64 and win-x64 remain unverified.

## Working agreement

Read applicable repository instructions and inspect the existing files, Git status and toolchains first. Use the open project root. Avoid a nested copy of the repository. Preserve unrelated work. If the workspace contains another application, keep Ferrum.Excel in its own directory.

Give a short implementation outline, then start coding in the same session. Work through the stages below in order. Verify each stage and continue without waiting for routine approvals. Keep a short checklist in `docs/progress.md` with commands run, results and the next unfinished task so another session can resume. If a toolchain or feed is unavailable, record the precise failure, complete independent work and identify the unverified steps. Never substitute a mock reader for the native implementation or invent results.

Keep everything local. Do not commit, push, create remote repositories, publish packages or change machine-wide settings.

## Product contract

Support reading one local `.xlsx` file, one named worksheet, an ordered selection of columns and an optional numeric `AtLeast` filter. Apply the filter in Rust before transferring the matching rows. Deliver results through synchronous batches. Keep this example compiling as an integration test and as the basis for the sample app.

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

Provide an unfiltered overload, optional scan settings and a `CancellationToken`. Allow filtering on a column that isn’t in the output. Expose one-based source row numbers, zero-based projected column ordinals, null checks and typed getters for text, booleans, integers and floating-point values. Support cooperative early exit from the consumer. Keep unsafe code internal.

Use C# 15, nullable references and idiomatic primary constructors where useful. Use stable Rust, xUnit and BenchmarkDotNet. The sheet scan is the column-selective reader in `native/ferrum_excel`, not Calamine’s cell walk. Verify actual APIs against installed package versions, pin compatible versions, generate lockfiles and record toolchain versions. Keep benchmark dependencies out of the shipping library.

## Stage 1 — Prove the expected output and establish the managed baseline

Create a solution with `src/Ferrum.Excel`, `tests/Ferrum.Excel.Tests`, `samples/Ferrum.Excel.Sample`, `benchmarks` and `native/ferrum_excel`. Add a cross-platform build entry point, a README and appropriate ignore rules. Keep generated spreadsheets, build output and benchmark artefacts out of version control.

Start with an independent, streaming fixture writer. Generate `policies.xlsx` once, outside the timed code. Sheet `Policies` has 40 headers in row 1 and 100,000 data rows. For each data index `n` from 1 through 100,000, write source row `n + 1`.

| Column | Header | Value |
| --- | --- | --- |
| A | PolicyId | Text `P` followed by `n` padded to six decimal digits |
| T | Region | Element `n % 4` of the zero-based list `["IE", "GB", "FR", "DE"]` |
| AN | PremiumCents | Numeric `10_000 + 100 * (n % 1_000)` |
| Other columns | Field followed by the two-digit, one-based column number `c` | For even `c` write the number `n + c`. For odd `c` write `Group-` followed by `(n + c) % 50`. |

Calculate expectations directly from the specification. Verify every returned field and source row in untimed tests. Also assert these independent totals with 64-bit arithmetic.

| Check | Unfiltered | PremiumCents ≥ 100,000 |
| --- | ---: | ---: |
| Rows | 100,000 | 10,000 |
| Rows per region | 25,000 | 2,500 |
| Sum in cents | 5,995,000,000 | 1,049,500,000 |
| First policy | P000001 | P000900 |
| Last policy | P100000 | P099999 |

Create benchmark adapters for `Sylvan.Data.Excel`, `ExcelReader.NET`, `ExcelDataReader` and `ClosedXML`. Use each reader’s efficient supported access path. Run correctness and baseline smoke checks before implementing Rust. If an adapter is blocked, document it and continue with the others.

## Stage 2 — Implement the Rust scan

Build a reusable Rust library with a small diagnostic CLI and a `cdylib` named `ferrum_excel`. Both entry points must call the same scanner. Inflate the worksheet and the shared-string table, byte-scan each row, and fully decode only the output columns and the filter column. Keep the workbook data for a single scan. Avoid loading an entire worksheet into a range, collecting every row, converting to JSON or calling .NET per cell.

Resolve exact, case-sensitive headers once. Reject empty or duplicate requested names, missing sheets, missing headers and ambiguous header matches. Honour the caller’s column order and preserve source coordinates across sparse cells and absent rows. Skip completely empty source rows. Preserve blanks in present rows as nulls. A blank filter value fails the predicate. Report a non-numeric filter value with the sheet and cell address. Never silently parse text identifiers as numbers. Check integrality, precision and range before converting a number to `Int64`.

Buffer the current row’s candidate values until the filter is known. Handle a filter column on either side of the projected fields. Default to 1,024 accepted rows or 1 MiB of batch payload, whichever comes first. Validate settings and use checked arithmetic. Flush a partial batch before a new row exceeds the byte limit. Reject an oversized single row clearly. Deliver the final partial batch exactly once and never emit empty batches.

Add Rust tests and run the CLI against both fixture cases. Record open, scan and batch preparation costs separately from end-to-end C# timings. Document that streaming the worksheet still incurs XML processing and workbook-level shared string costs.

## Stage 3 — Connect C# to Rust

Use source-generated `LibraryImport` bindings and a versioned C ABI with an explicit calling convention on both sides. Check ABI compatibility before scanning. Keep a small C header or equivalent specification alongside the implementation. Test structure sizes and offsets against the compiled library.

- Make one synchronous scan call per request with UTF-8 inputs, explicit lengths, a callback and per-call state. Use fixed-width fields, explicit status codes and documented ownership. Never expose Rust strings, vectors, references or Rust-layout enums across the ABI.
- Let Rust own reusable batch buffers. Represent cells with type tags, null information, numeric values and checked offsets into UTF-8 storage. Include source row numbers. Make one callback per batch. Never retain a managed pointer or invoke a callback after the scan returns.
- Expose borrowed views through a dedicated synchronous C# delegate, stack-only batch and row types, and pattern-based `foreach`. Keep pointer arithmetic behind bounds-checked accessors. Make copying retained values explicit. Add a test showing that copied values survive later batches.
- Contain Rust panics at the C boundary with an unwind-capable build. Catch managed exceptions inside callbacks, preserve them with `ExceptionDispatchInfo`, request termination and rethrow after native cleanup. Distinguish cancellation, normal early exit and failures.
- Use a thread-safe cancellation signal with a defined lifetime, for example a Rust-owned atomic flag behind a `SafeHandle`. Check cancellation before starting and periodically during scanning even if no rows match. Dispose cancellation registrations before freeing their state. Release per-scan handles on every exit path. Test simultaneous scans for isolation.
- Ensure the host native library is discoverable in build, test, sample and benchmark output from a clean checkout. Use a single reliable build dependency so concurrent .NET projects don’t race to build or copy the same binary.

Add small deterministic workbooks with hand-authored expectations for reordered and missing headers, a blank middle cell, skipped rows, Unicode, leading zeroes, booleans, integers, fractions, and values below, at and above the threshold. Include inline strings and shared strings. Test empty results, exact and partial batches, byte-limit flushes, malformed files, consumer exceptions and repeated cancellation. Exercise the real compiled native library from xUnit.

Define and test how dates, both Excel date systems, errors and formulas with or without cached results behave. A clear unsupported-value error with the cell location is acceptable for this prototype. Never evaluate formulas or silently substitute zero. Scope the prototype to trusted inputs if reliable decompression limits cannot be enforced. Explain the limitation in the README.

## Stage 4 — Measure the complete import

Run the public C# API against the same physical files as all correct managed adapters. Time file open through final consumption and disposal. Every implementation must return the same typed data to a shared C# consumer that reads both strings and the numeric value for each accepted row and computes the same deterministic checksum. Validate checksums outside the timed section. Let all readers filter before constructing output strings where possible. Exclude fixture generation and console output. Compare the Rust CLI separately for diagnostics.

1. Provide a quick smoke command with 1,000 rows and a Release benchmark command for the primary 100,000-row file, filtered and unfiltered. Run both. Compare 128, 1,024 and 4,096 rows per batch with a fixed 1 MiB cap. Use 1,024 for the predefined decision below.
2. Run the primary comparison in three independent launches with equal thread budgets. Record medians, variation, time to first useful result, input rows per second, accepted rows, managed allocations and peak resident memory. Measure peak memory in a fresh process per case including native allocations. Separate cold starts from warmed runs. Capture CPU, OS, SDK, compiler and dependency versions.
3. Include opt-in stress workloads for 100,000 rows with unique shared strings in the 37 unused columns, and 1,000,000 rows with eight columns and the three selected fields in A, D and H. Ensure the shared-string stress file actually uses the XLSX shared string table. Keep these out of routine tests.
4. Save raw results locally and summarise verified results in `docs/benchmarks.md`. If a full run cannot finish, give the exact resume command, label partial data clearly and leave the verdict open.

The performance target is that the NuGet package, called from C#, is faster than every correct managed reader in the harness on both the filtered and unfiltered 100,000-row workloads. The first numbers to beat are ExcelReader.NET at about 178 ms filtered and 232 ms unfiltered. Require correct results first. If the target is missed, profile the largest cost, improve the scanner, and rerun the identical comparison. Keep the original results. Report losses as clearly as wins. Never claim a speed-up from a smoke test.

## Stage 5 — Verify delivery

Build a local prerelease NuGet package for the host, even if the speed target is missed, to verify installation. Package actual native binaries under `runtimes/{rid}/native/`. Test the package from a temporary, clean .NET 11 console app using a local feed, isolated package cache and no project reference, Rust build step or manual binary copy. Run the sample and assert `10000 policies, 1049500000 cents`. Check that the library works from a different working directory.

Add CI jobs for `osx-arm64`, `linux-x64` and `win-x64`. Build and test each native asset on the matching platform, collect the binaries into one package and smoke-test that package on each platform. Keep publication disabled. Report only platforms actually verified. Document dependencies, licences, limitations, callback lifetimes, errors, build prerequisites and reproducible commands.

Keep the scope read-only. Defer workbook writing, styling, formula evaluation, other Excel formats, LINQ translation, object mapping, `DbDataReader`, parallel sheets and a shared Ferrum.Core package.

## Completion report

Run Rust formatting, Clippy and Rust tests, then the .NET Release build, xUnit tests, sample, benchmarks and local package smoke test. Fix any issues you can reproduce. Review the final diff for unrelated changes, generated files, exposed pointers and unfinished code.

Finish with a concise report of what works, exact commands to reproduce it, pass and fail counts, local package location, measured results, any unverified platforms or blocked steps, and the next engineering decision. Start now with the workspace inspection and Stage 1.
