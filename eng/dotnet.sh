#!/usr/bin/env bash
# Cross-platform entry point for the repo-local .NET 11 SDK.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
export DOTNET_ROOT="$ROOT/.dotnet"
export PATH="$DOTNET_ROOT:$PATH"
export DOTNET_NOLOGO=1
export DOTNET_CLI_TELEMETRY_OPTOUT=1
export DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1
if [[ ! -x "$DOTNET_ROOT/dotnet" ]]; then
  echo "Local .NET SDK not found at $DOTNET_ROOT/dotnet" >&2
  echo "Install 11.0.101 without changing machine-wide settings:" >&2
  echo "  curl -fsSL https://dot.net/v1/dotnet-install.sh | bash -s -- --version 11.0.101 --install-dir \"$DOTNET_ROOT\" --no-path" >&2
  exit 1
fi
exec "$DOTNET_ROOT/dotnet" "$@"
