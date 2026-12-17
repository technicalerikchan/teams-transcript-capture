#!/bin/sh
# Package this extension as a Firefox/Zen .xpi (manifest.firefox.json -> manifest.json).
set -e
cd "$(dirname "$0")"
DIST=dist-zen
XPI=teams-transcript-capture.xpi
rm -rf "$DIST" "$XPI"
mkdir -p "$DIST"
cp routing.js background.js content.js copilot.js popup.html popup.js "$DIST/"
cp manifest.firefox.json "$DIST/manifest.json"
(cd "$DIST" && zip -q -X "../$XPI" manifest.json routing.js background.js content.js copilot.js popup.html popup.js)
rm -rf "$DIST"
echo "Built $(pwd)/$XPI"
