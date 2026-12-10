#!/bin/bash
set -euo pipefail

source_root="$(cd "$(dirname "$0")/.." && pwd)"
output="${1:-$source_root/dist}"
python="${BUILD_PYTHON:-python3}"
architecture="${BRIDGE_ARCH:-$(uname -m)}"
identity="${DEVELOPER_ID:-}"
notary_profile="${NOTARY_PROFILE:-}"
minimum="${BRIDGE_MIN_MACOS:-14.0}"
work=$(/usr/bin/mktemp -d)
trap '/bin/rm -rf -- "$work"' EXIT

if [[ -n "$notary_profile" && -z "$identity" ]]; then
  echo 'Set DEVELOPER_ID to the Developer ID Application signing identity for notarization.' >&2
  exit 1
fi

notarize() {
  local submission="$1" target="$2"
  /usr/bin/xcrun notarytool submit "$submission" --keychain-profile "$notary_profile" \
    --wait --output-format plist > "$work/notary.plist"
  if [[ "$(/usr/libexec/PlistBuddy -c 'Print :status' "$work/notary.plist")" != Accepted ]]; then
    echo 'Apple did not accept the submission. Use its submission ID to inspect the notary log.' >&2
    /usr/libexec/PlistBuddy -c 'Print :id' "$work/notary.plist" >&2
    return 1
  fi
  /usr/bin/xcrun stapler staple "$target"
  /usr/bin/xcrun stapler validate "$target"
}

case "$architecture" in
  arm64|x86_64) slices=("$architecture") ;;
  universal2) slices=(arm64 x86_64) ;;
  *) printf 'Unsupported architecture %s\n' "$architecture" >&2; exit 1 ;;
esac

mkdir -p "$output"
output="$(cd "$output" && pwd)"
name="Outlook Calendar Bridge"
app="$output/$name.app"
bundle="$work/$name.app"
mkdir -p "$bundle/Contents/"{MacOS,Helpers,Resources}
cp "$source_root/macos/Info.plist" "$bundle/Contents/"
/usr/bin/plutil -replace LSMinimumSystemVersion -string "$minimum" "$bundle/Contents/Info.plist"
cp "$source_root"/{LICENSE,UNICODE-LICENSE.txt} "$bundle/Contents/Resources/"
cp "$source_root/macos/THIRD-PARTY-NOTICES.txt" "$bundle/Contents/Resources/"

# Build a standalone helper with its own Python runtime.
freeze=("$python" -m PyInstaller --noconfirm --onefile
  --target-architecture "$architecture" --name bridge-helper
  --distpath "$work/helper" --workpath "$work/work" --specpath "$work"
  --add-data "$source_root/graph.ps1:."
  --add-data "$source_root/install-tools.sh:."
  --add-data "$source_root/windows-zones.json:.")
if [[ -n "$identity" ]]; then
  freeze+=(--codesign-identity "$identity")
fi
MACOSX_DEPLOYMENT_TARGET="$minimum" "${freeze[@]}" "$source_root/bridge.py"
"$python" "$source_root/macos/check-runtime.py" "$work/helper/bridge-helper" "$minimum"
cp "$work/helper/bridge-helper" "$bundle/Contents/Helpers/"

sdk=$(/usr/bin/xcrun --sdk macosx --show-sdk-path)
for slice in "${slices[@]}"; do
  /usr/bin/xcrun swiftc -O -parse-as-library -swift-version 5 -sdk "$sdk" \
    -target "$slice-apple-macosx$minimum" "$source_root/macos/OutlookCalendarBridge.swift" \
    "$source_root/macos/CalendarMirror.swift" "$source_root/macos/MacEventLinks.swift" "$source_root/macos/TwoWayCalendar.swift" \
    "$source_root/macos/ConnectionTest.swift" "$source_root/macos/PhoneCalendar.swift" "$source_root/macos/PhonePairing.swift" \
    "$source_root/macos/OutlookAvailability.swift" \
    -o "$work/OutlookCalendarBridge-$slice"
done
if [[ "$architecture" == universal2 ]]; then
  /usr/bin/xcrun lipo -create "$work/OutlookCalendarBridge-arm64" "$work/OutlookCalendarBridge-x86_64" \
    -output "$bundle/Contents/MacOS/OutlookCalendarBridge"
else
  cp "$work/OutlookCalendarBridge-$architecture" "$bundle/Contents/MacOS/OutlookCalendarBridge"
fi

iconset="$work/AppIcon.iconset"
mkdir "$iconset"
for size in 16 32 128 256 512; do
  /usr/bin/sips -z "$size" "$size" "$source_root/macos/AppIcon.png" \
    --out "$iconset/icon_${size}x${size}.png" >/dev/null
  /usr/bin/sips -z "$((size * 2))" "$((size * 2))" "$source_root/macos/AppIcon.png" \
    --out "$iconset/icon_${size}x${size}@2x.png" >/dev/null
done
/usr/bin/iconutil -c icns "$iconset" -o "$bundle/Contents/Resources/AppIcon.icns"

if [[ -n "$identity" ]]; then
  /usr/bin/codesign --force --options runtime --timestamp --sign "$identity" "$bundle"
else
  /usr/bin/codesign --force --sign - "$bundle"
fi
/usr/bin/codesign --verify --deep --strict "$bundle"
if [[ -n "$notary_profile" ]]; then
  /usr/bin/ditto -c -k --keepParent "$bundle" "$work/application.zip"
  notarize "$work/application.zip" "$bundle"
  /usr/sbin/spctl --assess --type execute "$bundle"
fi

# Stapling can use extended attributes. Preserve Apple's ticket in signed distributions.
copy_flags=(--noextattr --noacl)
if [[ -n "$notary_profile" ]]; then copy_flags=(--noacl); fi
/usr/bin/ditto "${copy_flags[@]}" "$bundle" "$app"
mkdir "$work/disk"
ln -s /Applications "$work/disk/Applications"
cp "$source_root/macos/Start Here.txt" "$work/disk/Start Here.txt"
/usr/bin/ditto "${copy_flags[@]}" "$bundle" "$work/disk/$name.app"
if [[ -n "$notary_profile" ]]; then /usr/bin/xcrun stapler validate "$work/disk/$name.app"; fi
dmg="$output/Outlook-Calendar-Bridge-$architecture.dmg"
/usr/bin/hdiutil create -quiet -ov -format UDZO -fs HFS+ -volname "$name" \
  -srcfolder "$work/disk" "$dmg"
if [[ -n "$identity" ]]; then
  /usr/bin/codesign --force --timestamp --sign "$identity" "$dmg"
fi
if [[ -n "$notary_profile" ]]; then
  notarize "$dmg" "$dmg"
  /usr/sbin/spctl --assess --type open --context context:primary-signature "$dmg"
fi
printf 'Application: %s\nDisk image: %s\n' "$app" "$dmg"
