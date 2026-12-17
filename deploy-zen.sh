#!/bin/sh
# Rebuild the Zen/Firefox xpi and (re)install it into EVERY Zen profile.
# Usage: ./deploy-zen.sh    (then restart Zen for the new build to load)
set -e
cd "$(dirname "$0")"
./build-zen.sh
ZEN_DIR="$HOME/Library/Application Support/Zen"
for d in "$ZEN_DIR"/Profiles/*/; do
  [ -d "$d/extensions" ] || continue
  cp teams-transcript-capture.xpi "$d/extensions/teams-transcript-capture@erikchan.xpi"
  if ! grep -q "xpinstall.signatures.required" "$d/user.js" 2>/dev/null; then
    cat >> "$d/user.js" <<'EOF'
user_pref("xpinstall.signatures.required", false);
user_pref("extensions.autoDisableScopes", 0);
user_pref("extensions.enabledScopes", 15);
EOF
  fi
  echo "installed -> $(basename "$d")"
done
echo "Done. Fully quit Zen (Cmd+Q) and relaunch profiles to load the new build."
