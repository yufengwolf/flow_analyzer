#!/usr/bin/env bash
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
cd "$ROOT"

if command -v python3 >/dev/null 2>&1; then
  exec python3 entrypoints/cli/main.py "$@"
fi
if command -v python >/dev/null 2>&1; then
  exec python entrypoints/cli/main.py "$@"
fi

echo "Need Python 3.11+ on PATH" >&2
exit 1
