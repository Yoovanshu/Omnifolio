#!/bin/zsh
# Prepares the conversion engine: takes LibreOffice (downloaded, or from a saved copy), checks it against the
# publisher's checksum, trims it to what Word-to-PDF needs and re-signs it. The result is
# engine/<arch>/LibreOffice.app, which build.sh embeds in the app.
#
#   tools/fetch-engine.sh arm64              Apple Silicon
#   tools/fetch-engine.sh x86_64             Intel
#   tools/fetch-engine.sh arm64 --save-only  just download and keep the official file in tools/offline/
#
# OFFLINE USE: if tools/offline/ holds the official download and its .sha256 file (a "rebuild kit" has
# them), nothing is downloaded and no internet is needed. Set LO_OFFLINE_DIR to keep them elsewhere.
#
# The engine is pinned to one exact LibreOffice release on purpose: it never changes under the app, so a
# macOS, Word or LibreOffice update elsewhere can't alter how documents convert. Bump VERSION deliberately.
set -euo pipefail
cd "${0:A:h}/.."

VERSION="26.2.6.3"
ARCH="${1:-arm64}"
MODE="${2:-}"
case "$ARCH" in
  arm64)  DMG_ARCH="aarch64"; DMG_NAME="LibreOffice_${VERSION}_MacOS_aarch64.dmg" ;;
  x86_64) DMG_ARCH="x86_64";  DMG_NAME="LibreOffice_${VERSION}_MacOS_x86-64.dmg" ;;
  *) echo "usage: $0 arm64|x86_64 [--save-only]"; exit 2 ;;
esac
[[ -z "$MODE" || "$MODE" == "--save-only" ]] || { echo "usage: $0 arm64|x86_64 [--save-only]"; exit 2; }

OFFLINE_DIR="${LO_OFFLINE_DIR:-tools/offline}"
# The permanent archive: the "stable" download area drops a release as soon as a newer one is out.
BASE="https://downloadarchive.documentfoundation.org/libreoffice/old/$VERSION/mac/$DMG_ARCH"
WORK="$(mktemp -d)"
MNT=""
trap 'if [[ -n "$MNT" ]]; then hdiutil detach "$MNT" -quiet 2>/dev/null || true; fi; rm -rf "$WORK"' EXIT

DMG_FILE="$OFFLINE_DIR/$DMG_NAME"
if [[ -f "$DMG_FILE" && -f "$DMG_FILE.sha256" ]]; then
  echo "→ Using the saved copy in $OFFLINE_DIR (no download, no internet needed)"
  WANT=$(awk '{print $1}' "$DMG_FILE.sha256")
else
  echo "→ Looking up the download…"
  URL=$(curl -sIL -o /dev/null -w '%{url_effective}' "$BASE/$DMG_NAME")
  LEN=$(curl -sIL "$BASE/$DMG_NAME" | grep -i '^content-length' | tail -1 | tr -dc '0-9')
  WANT=$(curl -sL "$BASE/$DMG_NAME.sha256" | awk '{print $1}')
  [[ -n "$URL" && -n "$LEN" && ${#WANT} -eq 64 ]] || { echo "couldn't find $DMG_NAME ($BASE)"; exit 1; }

  # The default mirror can be slow; eight parallel ranged requests are several times faster.
  echo "→ Downloading $((LEN / 1048576)) MB in 8 parts…"
  CHUNK=$(( (LEN + 7) / 8 ))
  for i in {0..7}; do
    s=$((i * CHUNK)); e=$((s + CHUNK - 1)); (( e >= LEN )) && e=$((LEN - 1))
    curl -sL --fail --retry 3 -r "$s-$e" -o "$WORK/part$i" "$URL" &
  done
  wait
  cat "$WORK"/part{0..7} > "$WORK/engine.dmg"
  rm -f "$WORK"/part{0..7}
  DMG_FILE="$WORK/engine.dmg"
fi

GOT=$(shasum -a 256 "$DMG_FILE" | awk '{print $1}')
[[ "$GOT" == "$WANT" ]] || { echo "checksum mismatch (got $GOT, want $WANT)"; exit 1; }
echo "✓ checksum matches"

if [[ "$MODE" == "--save-only" ]]; then
  mkdir -p "$OFFLINE_DIR"
  if [[ "${DMG_FILE:A}" != "${OFFLINE_DIR:A}/$DMG_NAME" ]]; then cp "$DMG_FILE" "$OFFLINE_DIR/$DMG_NAME"; fi
  echo "$WANT  $DMG_NAME" > "$OFFLINE_DIR/$DMG_NAME.sha256"
  echo "✓ saved $OFFLINE_DIR/$DMG_NAME ($(du -h "$OFFLINE_DIR/$DMG_NAME" | cut -f1))"
  exit 0
fi

echo "→ Unpacking…"
MNT=$(hdiutil attach -nobrowse -readonly -noverify "$DMG_FILE" | tail -1 | awk -F'\t' '{print $NF}')
OUT="engine/$ARCH"
rm -rf "$OUT"; mkdir -p "$OUT"
ditto "$MNT/LibreOffice.app" "$OUT/LibreOffice.app"

echo "→ Trimming…"
python3 tools/trim-lo.py "$OUT/LibreOffice.app"
echo "→ Signing…"
python3 tools/sign-bundle.py "$OUT/LibreOffice.app" | tail -1
echo "✓ $OUT/LibreOffice.app ($(du -sh "$OUT/LibreOffice.app" | cut -f1))"
