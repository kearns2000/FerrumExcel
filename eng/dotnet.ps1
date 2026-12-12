# Cross-platform entry point for the repo-local .NET 11 SDK.
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Dotnet = Join-Path $Root ".dotnet/dotnet"
# $IsWindows exists only in PowerShell 6+. Windows PowerShell 5.1 sets OS=Windows_NT.
if ($IsWindows -or $env:OS -eq "Windows_NT") { $Dotnet += ".exe" }
$env:DOTNET_ROOT = Join-Path $Root ".dotnet"
$env:DOTNET_NOLOGO = "1"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
$env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE = "1"
if (-not (Test-Path $Dotnet)) {
    Write-Error "Local .NET SDK not found at $Dotnet. Install 11.0.101 into `$Root/.dotnet."
}
& $Dotnet @args
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
