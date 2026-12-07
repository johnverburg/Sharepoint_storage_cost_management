#!/bin/bash
# Builds Johnny Bravo SharePoint Cost Management on this Mac (Apple Silicon) and installs it in /Applications.
# An app you build yourself gets no quarantine flag, so it opens without a Gatekeeper prompt.
set -euo pipefail
cd "$(dirname "$0")"
ADHOC=""

APP_NAME="Johnny Bravo SharePoint Cost Management"
if [ "$(uname -m)" != "arm64" ]; then
  echo "This script is meant for a Mac with Apple Silicon (M-series chip)."; exit 1
fi
if ! command -v npm >/dev/null 2>&1; then
  echo "Node.js is missing. Install it with 'brew install node' or from https://nodejs.org, then run this script again."
  exit 1
fi

echo "==> Installing dependencies"
npm ci --no-audit --no-fund

echo "==> Running tests"
npm test

if security find-identity -v -p codesigning 2>/dev/null | grep -q "Developer ID Application"; then
  echo "==> Developer ID certificate found: signing the app with it"
else
  echo "==> No Developer ID certificate found: ad-hoc signing the app (fine for this Mac)"
  ADHOC="-c.mac.identity=- -c.mac.hardenedRuntime=false"
fi

echo "==> Building app and DMG"
npm run dist:mac -- ${ADHOC:-}

APP="release/mac-arm64/$APP_NAME.app"
echo "==> Verifying signature"
codesign --verify --deep --strict --verbose=2 "$APP"

echo "==> Installing in /Applications"
osascript -e "quit app \"$APP_NAME\"" >/dev/null 2>&1 || true
rm -rf "/Applications/$APP_NAME.app"
ditto "$APP" "/Applications/$APP_NAME.app"

echo
echo "Done. The DMG for other Macs is in: $(pwd)/release"
open "/Applications/$APP_NAME.app"
