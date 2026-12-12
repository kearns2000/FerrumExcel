# Build and test Ferrum.Excel.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Config = if ($env:CONFIG) { $env:CONFIG } else { "Release" }
& "$PSScriptRoot/dotnet.ps1" build "$Root/Ferrum.Excel.slnx" -c $Config
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& "$PSScriptRoot/dotnet.ps1" test "$Root/Ferrum.Excel.slnx" -c $Config --no-build @args
exit $LASTEXITCODE
