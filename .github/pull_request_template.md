## Summary

Briefly describe what this PR changes and why.

## Checklist

- [ ] I ran `./eng/dotnet.sh build Ferrum.Excel.slnx -c Release` (or `./eng/build.sh`)
- [ ] I ran native tests: `cargo test --manifest-path native/ferrum_excel/Cargo.toml`
- [ ] I ran managed tests: `./eng/dotnet.sh test tests/Ferrum.Excel.Tests -c Release`
- [ ] Docs / comments updated if public behavior changed
- [ ] Related issue linked (if any)

## Test plan

How you verified the change (commands, fixtures, platforms). Note: local packaging here is typically `osx-arm64` only.
