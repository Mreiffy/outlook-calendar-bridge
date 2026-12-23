#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
work=$(mktemp -d)
trap '/bin/rm -rf -- "$work"' EXIT
"${BUILD_PYTHON:-python3}" -m unittest discover -q
support="$HOME/Library/Application Support/Syncalo/tools"
[[ -d "$support" ]] || support="$HOME/Library/Application Support/Outlook Calendar Bridge/tools"
pwsh="${BRIDGE_PWSH:-$support/powershell/pwsh}"
module="${BRIDGE_GRAPH_MODULE:-$support/graph/Microsoft.Graph.Authentication.psd1}"
if [[ -x "$pwsh" && -f "$module" ]]; then
  for script in test_graph.ps1 test_graph_write.ps1; do
    "$pwsh" -NoProfile -NonInteractive -File "$script" -ModulePath "$module"
  done
else
  echo "PowerShell fixtures skipped. Set BRIDGE_PWSH and BRIDGE_GRAPH_MODULE to run them."
fi
flags=(-parse-as-library -swift-version 5 -target "$(uname -m)-apple-macosx14.0")
for spec in macos/tests/*Check.swift; do
  /usr/bin/xcrun swiftc "${flags[@]}" -D BRIDGE_TESTS macos/*.swift "$spec" -o "$work/check"
  "$work/check"
done
