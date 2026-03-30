#!/bin/bash
# Package the GLaDOS voice pack into a tar.gz ready for Valetudo upload
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
RELEASE_DIR="$(dirname "$SCRIPT_DIR")"
VOICE_DIR="$RELEASE_DIR/voice_pack"
OUTPUT="$RELEASE_DIR/glados_voice_pack.tar.gz"

echo "Packaging GLaDOS voice pack..."
cd "$VOICE_DIR"
tar -czf "$OUTPUT" *.ogg
MD5=$(md5sum "$OUTPUT" | cut -d' ' -f1)
SIZE=$(stat -c%s "$OUTPUT" 2>/dev/null || stat -f%z "$OUTPUT" 2>/dev/null)

echo ""
echo "Done! Created: $OUTPUT"
echo ""
echo "=== Valetudo Install Info ==="
echo "File:     glados_voice_pack.tar.gz"
echo "Size:     $SIZE bytes"
echo "MD5:      $MD5"
echo "Lang ID:  T2"
echo ""
echo "1. Host this file on a local HTTP server:"
echo "   cd $(dirname "$OUTPUT") && python3 -m http.server 8000"
echo ""
echo "2. In Valetudo: Robot Settings > Misc Settings > Voice packs"
echo "   URL:  http://<your-ip>:8000/glados_voice_pack.tar.gz"
echo "   MD5:  $MD5"
echo "   Lang: T2"
