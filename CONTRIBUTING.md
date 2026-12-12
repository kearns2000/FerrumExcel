# Contributing to Ferrum.Excel

Thanks for your interest in contributing. By participating, you agree to follow the [Code of Conduct](CODE_OF_CONDUCT.md).

## Prerequisites

- **.NET SDK 11.0.101** under `.dotnet/` (repo-local; does not change a machine-wide install). `./eng/dotnet.sh` selects it. If the SDK is missing:

  ```bash
  curl -fsSL https://dot.net/v1/dotnet-install.sh | bash -s -- --version 11.0.101 --install-dir .dotnet --no-path
  ```

- **Rust** with Cargo (development here used Rust 1.92 on `aarch64-apple-darwin`). The native crate lives in `native/ferrum_excel`.
- A **64-bit** process. Native libraries have been built, tested, and timed for `osx-arm64`, `win-x64`, and `linux-x64`. Ferrum is faster on all three for the 100,000-row and 1,000,000-row policies files, filtered and unfiltered. A single nupkg containing all three RIDs was not assembled here.

## Build and test

Use `./eng/dotnet.sh` for all .NET commands so the repo-local SDK is used.

```bash
# Build the solution
./eng/dotnet.sh build Ferrum.Excel.slnx -c Release

# Native crate tests
cargo test --manifest-path native/ferrum_excel/Cargo.toml

# Managed tests
./eng/dotnet.sh test tests/Ferrum.Excel.Tests -c Release

# Or build + test the solution in one step
./eng/build.sh
```

Optional local checks:

```bash
# Sample (pass a path to an .xlsx workbook)
./eng/dotnet.sh run --project samples/Ferrum.Excel.Sample -c Release -- /path/to/workbook.xlsx

# Small benchmark smoke
./eng/dotnet.sh run --project benchmarks/Ferrum.Excel.Benchmarks -c Release -- --rows 1000

# Pack the local NuGet (osx-arm64 native payload in this environment)
./eng/dotnet.sh pack src/Ferrum.Excel/Ferrum.Excel.csproj -c Release -o artifacts/packages
```

## Pull requests

1. Open an issue first for larger changes so scope can be discussed.
2. Keep changes focused; match existing naming and layout in `src/`, `native/`, and `tests/`.
3. Run the build and tests above before opening a PR.
4. Fill out the pull request template and link related issues.

## Reporting issues

Use the GitHub issue templates for bugs and feature requests. For conduct concerns, see [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md).
