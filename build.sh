#!/bin/zsh
# Builds "Omnifolio.app" with the bundled LibreOffice engine, and a .dmg for each Mac type.
#
#   ./build.sh                 build every engine found in ./engine (arm64 and/or x86_64)
#   ./build.sh arm64           only Apple Silicon
#
# Needs only the Xcode Command Line Tools. The engines come from tools/fetch-engine.sh, which downloads
# LibreOffice, trims it and re-signs it into engine/<arch>/LibreOffice.app.
set -euo pipefail
cd "${0:A:h}"

APP_NAME="Omnifolio"
EXEC="Omnifolio"
MIN_OS="14.0"
BUILD="build"
VERSION=$(/usr/libexec/PlistBuddy -c "Print CFBundleShortVersionString" Resources/Info.plist)
ARCHS=("$@")
[[ ${#ARCHS[@]} -eq 0 ]] && ARCHS=(arm64 x86_64)

typeset -A LABEL
LABEL=(arm64 "AppleSilicon" x86_64 "Intel")

rm -rf "$BUILD"
mkdir -p "$BUILD/obj"

echo "→ Compiling the app…"
for arch in "${ARCHS[@]}"; do
  swiftc -O -wmo -swift-version 6 -parse-as-library \
    -target "$arch-apple-macos$MIN_OS" \
    Sources/*.swift -o "$BUILD/obj/$EXEC-$arch" &
done
wait

built=0
for arch in "${ARCHS[@]}"; do
  ENGINE="engine/$arch/LibreOffice.app"
  if [[ ! -d "$ENGINE" ]]; then
    echo "⚠ skipping $arch: $ENGINE not found (run tools/fetch-engine.sh $arch)"
    continue
  fi
  OUT="$BUILD/${LABEL[$arch]}"
  APP="$OUT/$APP_NAME.app"
  mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"

  echo "→ [$arch] Assembling the app…"
  # A thin binary matching the engine inside: macOS then refuses the wrong download up front, instead of the
  # app opening and then failing to start an engine built for the other chip.
  cp "$BUILD/obj/$EXEC-$arch" "$APP/Contents/MacOS/$EXEC"
  cp Resources/Info.plist "$APP/Contents/Info.plist"
  printf 'APPL????' > "$APP/Contents/PkgInfo"
  cp Resources/*.py Resources/SelfTest.docx "$APP/Contents/Resources/"
  cp LICENSE "$APP/Contents/Resources/LICENSE.txt"
  cp THIRD-PARTY-NOTICES.txt "$APP/Contents/Resources/"
  cp Icon/AppIcon.icns "$APP/Contents/Resources/AppIcon.icns"
  ditto "$ENGINE" "$APP/Contents/Resources/LibreOffice.app"
  # The engine is a private helper, not an app of its own: no Dock icon, and it must not register with macOS
  # as a handler for .docx/.odt files (it would show up under "Open With"), nor ship QuickLook plug-ins.
  NESTED="$APP/Contents/Resources/LibreOffice.app"
  PLIST="$NESTED/Contents/Info.plist"
  /usr/libexec/PlistBuddy -c "Add :LSUIElement bool true" "$PLIST" 2>/dev/null || /usr/libexec/PlistBuddy -c "Set :LSUIElement true" "$PLIST"
  for key in CFBundleDocumentTypes UTExportedTypeDeclarations UTImportedTypeDeclarations CFBundleURLTypes; do
    /usr/libexec/PlistBuddy -c "Delete :$key" "$PLIST" 2>/dev/null || true
  done
  rm -rf "$NESTED/Contents/PlugIns" "$NESTED/Contents/Library"

  echo "→ [$arch] Signing (ad-hoc, inside out)…"
  python3 tools/sign-bundle.py "$APP" | tail -1

  if [[ -n "${NO_DMG:-}" ]]; then echo "✓ $APP (no disk image: NO_DMG set)"; built=$((built + 1)); continue; fi
  echo "→ [$arch] Creating the disk image…"
  STAGE="$OUT/dmg"
  mkdir -p "$STAGE"
  ditto "$APP" "$STAGE/$APP_NAME.app"
  ln -s /Applications "$STAGE/Applications"
  cp LICENSE "$STAGE/License.txt"
  cp THIRD-PARTY-NOTICES.txt "$STAGE/Third-Party Notices.txt"
  DMG="$BUILD/Omnifolio-$VERSION-${LABEL[$arch]}.dmg"
  hdiutil create -quiet -volname "$APP_NAME" -srcfolder "$STAGE" -fs HFS+ -format ULMO -ov "$DMG"
  rm -rf "$STAGE"
  echo "✓ $APP"
  echo "✓ $DMG ($(du -h "$DMG" | cut -f1))"
  built=$((built + 1))
done
rm -rf "$BUILD/obj"
[[ $built -gt 0 ]] || { echo "nothing built"; exit 1; }
