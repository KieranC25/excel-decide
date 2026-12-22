#!/usr/bin/env bash
# Compiles DecideHelper.applescript and installs it where Excel's AppleScriptTask can find it.
# Read DecideHelper.applescript first: it is 15 lines and only ever POSTs to 127.0.0.1:8080.
set -euo pipefail
SRC="$(cd "$(dirname "$0")" && pwd)/DecideHelper.applescript"
DEST_DIR="$HOME/Library/Application Scripts/com.microsoft.Excel"
mkdir -p "$DEST_DIR"
osacompile -o "$DEST_DIR/DecideHelper.scpt" "$SRC"
echo "Installed: $DEST_DIR/DecideHelper.scpt"
