# Ferrum.Excel progress

Resume from the first unchecked stage. Do not invent timings or substitute a mock native reader.

## Toolchains observed

- OS: macOS 26.7.1 (arm64), darwin 25.6.0
- Machine SDKs before this repo: .NET 9.0.306 and 10.0.300 at `/usr/local/share/dotnet` (not used)
- Repo-local SDK: .NET 11.0.101 with runtime 11.0.1, installed under `.dotnet/` (gitignored, not machine-wide)
- Host `dotnet` inside the Cursor sandbox exits because AdvSimd/LSE are hidden. Run `./eng/dotnet.sh` outside the sandbox.
- Rust: rustc 1.92.0 (ded5c06cf 2025-12-08), cargo 1.92.0, host aarch64-apple-darwin
- Calamine 0.40.0, lockfile `native/ferrum_excel/Cargo.lock`
- Pinned managed readers: Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ExcelReader.NET 7.5.4, ClosedXML 0.105.1, Hypaxel 0.5.0, XLSight 0.8.6 (comparisons harness only; both run on net11)
- xUnit 2.9.3, BenchmarkDotNet 0.15.8 (benchmark project, not the shipping library)

## Stage 1 — managed baseline

- [x] Solution `Ferrum.Excel.slnx` with library, comparisons, tests, sample, benchmarks
- [x] Streaming `policies.xlsx` writer and independent expectations
- [x] Managed adapters and correctness tests
- [x] Baseline smoke run recorded here

`dotnet test tests/Ferrum.Excel.Tests -c Release` originally Passed 19, Failed 0. The current suite is 36 tests and includes the native cases. All four managed readers match the 100,000-row fixture, filtered and unfiltered.

Smoke (`--rows 1000`): every reader, including Ferrum, agreed on checksums. Unfiltered 1000 rows, filtered 100 rows. Those times are a cold smoke check, not the performance claim.

## Stage 2 — Rust scan

- [x] Calamine streaming scanner shared by the library and `ferrum-excel` CLI
- [x] `cargo fmt`, `cargo clippy --all-targets -- -D warnings`, `cargo test`
- [x] CLI against the C# 100,000-row fixture

`cargo test`: library tests passed, integration 16 passed, 1 ignored profile test, 0 failed.

Release CLI on the shared-string fixture (batch defaults 1024 rows / 1 MiB). These are native-only timings and are not a C# speed claim.

| Case | open_us | scan_us | batch_prep_us | accepted | sum | first | last |
| --- | ---: | ---: | ---: | ---: | ---: | --- | --- |
| Unfiltered | 36049 | 932258 | 2476 | 100000 | 5995000000 | P000001 | P100000 |
| PremiumCents ≥ 100000 | 39872 | 941880 | 284 | 10000 | 1049500000 | P000900 | P099999 |

Streaming still pays worksheet XML parsing and the workbook shared-string table during open. Empty inline and shared strings are blanks. Zip decompression limits are not enforced.

## Stage 3 — C# ABI

- [x] Public `Excel.Scan` API, `LibraryImport`, native build dependency
- [x] xUnit against the cdylib, including the sample contract on the 100,000-row file

`dotnet test Ferrum.Excel.slnx -c Release`: Passed 36, Failed 0.

## Stage 4 — Measurements

- [x] Three fresh-process launches, filtered and unfiltered, batch 1024, plus Ferrum batches 128 and 4096
- [x] Verdict recorded in `docs/benchmarks.md`
- [x] BenchmarkDotNet 0.15.8 in-process, one warmup and one iteration, recorded in `docs/benchmarks.md`

That first measurement missed its time target (filtered about 584% of ExcelReader.NET, unfiltered about 445%). Unfiltered peak RSS met (Ferrum about 64.6 MB versus ExcelReader.NET about 80.0 MB). A release profile showed `next_cell` on 4,000,040 cells costs about 937 ms. The scanner was later rewritten off Calamine. The first launch set with an unusable `PeakWorkingSet64` column is `artifacts/benchmarks/release-run1.json`. The standing result is in `docs/benchmarks.md`: Ferrum is faster on macOS, Windows, and Linux, at 100,000 and 1,000,000 rows, filtered and unfiltered.

## Stage 5 — Package and CI

- [x] Local prerelease package with `runtimes/{osx-arm64,linux-x64,win-x64}/native/` natives when packed from CI artifacts
- [x] Clean console app, isolated package cache, no project reference. Printed `10000 policies, 1049500000 cents` from the app directory and from `/tmp`. The in-repo sample printed the same line from `/tmp`.
- [x] CI + nuget.org trusted publishing: `v0.1.0-alpha.1` published; `v0.1.0-alpha.2` adds PackageIcon/README logo fix and expanded PackageTags.
- [x] `linux-x64` and `win-x64` were built, tested, and timed locally (Ubuntu 22.04 WSL2 and Windows). Ferrum is faster on both, at both file sizes, filtered and unfiltered.

## Commands

```bash
./eng/dotnet.sh --version
cargo test --manifest-path native/ferrum_excel/Cargo.toml
./eng/dotnet.sh test Ferrum.Excel.slnx -c Release
./eng/dotnet.sh run --project benchmarks/Ferrum.Excel.Benchmarks -c Release -- --release
./eng/dotnet.sh pack src/Ferrum.Excel/Ferrum.Excel.csproj -c Release -o artifacts/packages
```

## Patrick’s limits decisions (2026-12-12)

1. Do all three in order: harness (Hypaxel + XLSight) → unfiltered every-sample bar → streaming inflate.
2. Pin Hypaxel 0.5.0 and XLSight 0.8.6 in comparisons only. If XLSight won’t restore/run on net11, continue with Hypaxel only and record why.
3. Unfiltered bar is STRICT: every Ferrum warm sample must beat every warm sample of every correct competitor (including Hypaxel/XLSight). Median win is not enough.
4. Memory is time-first: report peak RSS but don’t gate on it. Keep streaming inflate only if it does not slow warm times or break the every-sample bar; otherwise revert and report RSS.

## Limits workstreams (2026-12-12) — done

1. **Harness:** Hypaxel 0.5.0 + XLSight 0.8.6 in comparisons; both restore/run on net11; checksums match.
2. **Every-sample bar:** MET on filtered and unfiltered (5+ launches). Closest competitor remains ExcelReader.NET.
3. **Streaming inflate:** KEPT. Warm times not slower than one-shot; peak RSS median ~82.7 MB unfiltered / ~75.5 MB filtered (was ~193–201 MB). See `docs/benchmarks.md` and `artifacts/benchmarks/release.json`.

xUnit Release: 42 passed. Rust: 16 passed, 1 ignored. No commit/push in this pass.

## Current speed claim

Ferrum is faster on macOS, Windows, and Linux for the policies fixtures at 100,000 and 1,000,000 rows, filtered and unfiltered. macOS is the seven-reader harness. Windows and Linux each beat ExcelReader.NET on every warm sample in all four workloads. Details are in the README and at the top of `docs/benchmarks.md`.

## Next unfinished task

Publish `0.1.0` by pushing tag `v0.1.0` after these changes are on `main`. `0.1.0-alpha.1` and `0.1.0-alpha.2` are already on nuget.org.
