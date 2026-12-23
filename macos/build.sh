#!/bin/bash
set -euo pipefail

source_root="$(cd "$(dirname "$0")/.." && pwd)"
output="${1:-$source_root/dist}"
python="${BUILD_PYTHON:-python3}"
architecture="${BRIDGE_ARCH:-$(uname -m)}"
identity="${DEVELOPER_ID:-}"
notary_profile="${NOTARY_PROFILE:-}"
edition="${BRIDGE_EDITION:-community}"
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
    ${NOTARY_KEYCHAIN:+--keychain "$NOTARY_KEYCHAIN"} \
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
name="Syncalo"
app="$output/$name.app"
bundle="$work/$name.app"
mkdir -p "$bundle/Contents/"{MacOS,Helpers,Resources}
cp "$source_root/macos/Info.plist" "$bundle/Contents/"
"$python" "$source_root/macos/configure.py" "$bundle/Contents/Info.plist"
/usr/bin/plutil -replace LSMinimumSystemVersion -string "$minimum" "$bundle/Contents/Info.plist"
cp "$source_root"/{LICENSE,UNICODE-LICENSE.txt} "$bundle/Contents/Resources/"
cp "$source_root/macos/THIRD-PARTY-NOTICES.txt" "$bundle/Contents/Resources/"
cp "$source_root"/{PRIVACY,TERMS}.txt "$bundle/Contents/Resources/"
swift_flags=(-parse-as-library -swift-version 5)
if [[ "$edition" == commercial ]]; then
  # Verify the pinned upstream framework before signing it with our Developer ID.
  /usr/bin/curl --fail --location --silent --show-error --retry 2 --max-time 120 'https://github.com/sparkle-project/Sparkle/releases/download/2.10.1/Sparkle-2.10.1.tar.xz' -o "$work/sparkle.tar.xz"
  printf '%s  %s\n' 1a856d2a9edb8e628de88121d7be04cf0e2167f8641650b78fca00b14244cf27 "$work/sparkle.tar.xz" | /usr/bin/shasum -a 256 -c -
  mkdir "$work/sparkle"
  /usr/bin/tar -xf "$work/sparkle.tar.xz" -C "$work/sparkle"
  /usr/bin/codesign --verify --deep --strict "$work/sparkle/Sparkle.framework"
  mkdir "$bundle/Contents/Frameworks"
  framework="$bundle/Contents/Frameworks/Sparkle.framework"
  /usr/bin/ditto "$work/sparkle/Sparkle.framework" "$framework"
  cp "$work/sparkle/LICENSE" "$bundle/Contents/Resources/Sparkle-LICENSE.txt"
  for service in XPCServices/Downloader.xpc XPCServices/Installer.xpc Autoupdate Updater.app; do
    /usr/bin/codesign --force --options runtime --timestamp --preserve-metadata=entitlements \
      --sign "$identity" "$framework/Versions/B/$service"
  done
  /usr/bin/codesign --force --options runtime --timestamp --sign "$identity" "$framework"
  swift_flags+=(-D SIGNED_UPDATES -F "$bundle/Contents/Frameworks" -framework Sparkle -Xlinker -rpath -Xlinker @executable_path/../Frameworks)
fi

# Build a standalone helper with its own Python runtime.
freeze=("$python" -m PyInstaller --noconfirm --onefile
  --target-architecture "$architecture" --name bridge-helper
  --distpath "$work/helper" --workpath "$work/work" --specpath "$work"
  --add-data "$source_root/windows-zones.json:.")
if [[ "$edition" == community ]]; then
  freeze+=(--add-data "$source_root/graph.ps1:." --add-data "$source_root/install-tools.sh:.")
fi
if [[ -n "$identity" ]]; then
  freeze+=(--codesign-identity "$identity")
fi
MACOSX_DEPLOYMENT_TARGET="$minimum" "${freeze[@]}" "$source_root/bridge.py"
"$python" "$source_root/macos/check-runtime.py" "$work/helper/bridge-helper" "$minimum"
cp "$work/helper/bridge-helper" "$bundle/Contents/Helpers/"

sdk=$(/usr/bin/xcrun --sdk macosx --show-sdk-path)
for slice in "${slices[@]}"; do
  /usr/bin/xcrun swiftc -O "${swift_flags[@]}" -sdk "$sdk" \
    -target "$slice-apple-macosx$minimum" "$source_root/macos/SyncaloApp.swift" \
    "$source_root/macos/CalendarMirror.swift" "$source_root/macos/MacEventLinks.swift" "$source_root/macos/TwoWayCalendar.swift" \
    "$source_root/macos/ConnectionTest.swift" "$source_root/macos/PhoneCalendar.swift" "$source_root/macos/PhonePairing.swift" \
    "$source_root/macos/OutlookAvailability.swift" "$source_root/macos/LoginItem.swift" \
    "$source_root/macos/Overlaps.swift" "$source_root/macos/SyncAlerts.swift" "$source_root/macos/PreviousInstall.swift" \
    "$source_root/macos/MicrosoftSignIn.swift" "$source_root/macos/Updates.swift" \
    -o "$work/Syncalo-$slice"
done
if [[ "$architecture" == universal2 ]]; then
  /usr/bin/xcrun lipo -create "$work/Syncalo-arm64" "$work/Syncalo-x86_64" \
    -output "$bundle/Contents/MacOS/Syncalo"
else
  cp "$work/Syncalo-$architecture" "$bundle/Contents/MacOS/Syncalo"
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

# The hardened runtime refuses Calendar access, without asking the user, unless the app declares it.
entitlements="$source_root/macos/Syncalo.entitlements"
if [[ -n "$identity" ]]; then
  /usr/bin/codesign --force --options runtime --timestamp --entitlements "$entitlements" --sign "$identity" "$bundle"
else
  /usr/bin/codesign --force --entitlements "$entitlements" --sign - "$bundle"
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
if [[ "$edition" != community ]]; then
  cp "$source_root/macos/Registered Setup.txt" "$work/disk/Start Here.txt"
fi
if [[ -n "$notary_profile" ]]; then
  # Notarized copies open normally. Leave out the steps for an unverified developer.
  /usr/bin/sed -i '' '/^If macOS says it cannot verify the developer/,$d' "$work/disk/Start Here.txt"
fi
/usr/bin/ditto "${copy_flags[@]}" "$bundle" "$work/disk/$name.app"
if [[ -n "$notary_profile" ]]; then /usr/bin/xcrun stapler validate "$work/disk/$name.app"; fi
dmg="$output/Syncalo-$architecture.dmg"
/usr/bin/hdiutil create -quiet -ov -format UDZO -fs HFS+ -volname "$name" \
  -srcfolder "$work/disk" "$dmg"
if [[ -n "$identity" ]]; then
  /usr/bin/codesign --force --timestamp --sign "$identity" "$dmg"
fi
if [[ -n "$notary_profile" ]]; then
  notarize "$dmg" "$dmg"
  /usr/sbin/spctl --assess --type open --context context:primary-signature "$dmg"
fi
if [[ "$edition" == commercial ]]; then
  # Stage a versioned, signed feed locally. Publishing is a separate release decision.
  mkdir -p "$output/updates"
  version=$(/usr/libexec/PlistBuddy -c 'Print :CFBundleShortVersionString' "$bundle/Contents/Info.plist")
  cp "$dmg" "$output/updates/Syncalo-$version.dmg"
  "$work/sparkle/bin/generate_appcast" --download-url-prefix "${BRIDGE_UPDATE_FEED%/*}/" \
    -o "$output/updates/${BRIDGE_UPDATE_FEED##*/}" "$output/updates"
fi
printf 'Application: %s\nDisk image: %s\n' "$app" "$dmg"
