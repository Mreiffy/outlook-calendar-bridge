#!/bin/bash
set -euo pipefail
umask 077
install_directory=${1:-"$HOME/Library/Application Support/Outlook Calendar Bridge"}
mkdir -p -- "$install_directory"
cd -- "$install_directory"
mkdir -p tools
stage=$(/usr/bin/mktemp -d "$PWD/tools/.install.XXXXXX")
trap '/bin/rm -rf -- "$stage"' EXIT

case "$(/usr/bin/uname -m)" in
  arm64) arch=arm64; powershell_hash=76449f078f30193fce9cdf6610b77fda14f4224cafcbdf230245ec0dab9ef10d ;;
  x86_64) arch=x64; powershell_hash=61906bf8f407ef5cc263874c904c551d69fbb61d42dbd8f848a461ec47bf68b5 ;;
  *) echo "Unsupported Mac architecture." >&2; exit 1 ;;
esac

download() {
  /usr/bin/curl --fail --silent --show-error --location --retry 2 --max-time 180 "$1" -o "$2"
  printf '%s  %s\n' "$3" "$2" | /usr/bin/shasum -a 256 -c -
}

if [[ ! -x tools/powershell/pwsh ]]; then
  download "https://github.com/PowerShell/PowerShell/releases/download/v7.7.0/powershell-7.7.0-osx-$arch.tar.gz" "$stage/powershell.tar.gz" "$powershell_hash"
  mkdir "$stage/powershell"
  /usr/bin/tar -xzf "$stage/powershell.tar.gz" -C "$stage/powershell"
  /bin/chmod +x "$stage/powershell/pwsh"
  mv "$stage/powershell" tools/
fi

if [[ ! -f tools/graph/Microsoft.Graph.Authentication.psd1 ]]; then
  download "https://www.powershellgallery.com/api/v2/package/Microsoft.Graph.Authentication/2.42.0" "$stage/graph.zip" 25b730d422c9fd41e10543ed524794a16a501ad47d300dfbb8ea861c30f3b802
  mkdir "$stage/graph"
  /usr/bin/unzip -q "$stage/graph.zip" -d "$stage/graph"
  mv "$stage/graph" tools/
fi

POWERSHELL_TELEMETRY_OPTOUT=1 POWERSHELL_UPDATECHECK=Off \
  tools/powershell/pwsh -NoProfile -NonInteractive -Command \
  'Import-Module ./tools/graph/Microsoft.Graph.Authentication.psd1 -ErrorAction Stop; (Get-Command Connect-MgGraph).Source'
