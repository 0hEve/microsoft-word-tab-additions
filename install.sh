#!/bin/bash
# Installs "Tabs for Microsoft Word" on this Mac.
#
#   curl -fsSL https://github.com/0hEve/microsoft-word-tab-additions/releases/latest/download/install.sh | bash
#
# What it does:
#   1. Downloads the add-in and its small helper app into
#      ~/Library/Application Support/WordTabAdditions
#   2. Creates a certificate that only this Mac trusts, so Word can load the add-in
#      from your own computer (macOS asks for your password once).
#   3. Starts the helper in the background at login (it serves the add-in to Word,
#      works offline, and checks for updates once a day).
#   4. Adds the add-in to Word.
#
# Developers: `./install.sh --from-source` installs the code in this folder instead.
set -euo pipefail

REPO="0hEve/microsoft-word-tab-additions"
APP="$HOME/Library/Application Support/WordTabAdditions"
LABEL="com.wordtabadditions.helper"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
PORT=47913
WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
WORK="$(mktemp -d -t word-tabs)"
trap 'rm -rf "$WORK"' EXIT

say() { printf '%s\n' "$*"; }

if [ "$(uname)" != "Darwin" ]; then
  say "This installer is for macOS."
  exit 1
fi

mkdir -p "$APP"

if [ "${1:-}" = "--from-source" ]; then
  SRC="$(cd "$(dirname "$0")" && pwd)"
  say "Building from ${SRC}…"
  mkdir -p "$WORK/pkg/bin"
  (cd "$SRC/helper" && ${GO:-go} build -ldflags "-X main.version=$(cat "$SRC/VERSION")" -o "$WORK/pkg/bin/word-tabs-helper" .)
  cp -R "$SRC/addin" "$WORK/pkg/www"
  cp "$SRC/VERSION" "$SRC/manifest.xml" "$WORK/pkg/"
else
  say "Downloading…"
  BASE="https://github.com/$REPO/releases/latest/download"
  curl -fsSL "$BASE/word-tabs-mac.zip" -o "$WORK/word-tabs-mac.zip"
  curl -fsSL "$BASE/SHA256SUMS" -o "$WORK/SHA256SUMS"
  (cd "$WORK" && grep " word-tabs-mac.zip" SHA256SUMS | shasum -a 256 -c - >/dev/null) || { say "Download check failed. Please try again."; exit 1; }
  mkdir -p "$WORK/pkg"
  unzip -q "$WORK/word-tabs-mac.zip" -d "$WORK/pkg"
fi

# Stop the old helper (if any) before replacing files.
launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null || true

rm -rf "$APP/www" "$APP/bin"
mkdir -p "$APP/bin"
cp -R "$WORK/pkg/www" "$APP/www"
cp "$WORK/pkg/bin/word-tabs-helper" "$APP/bin/word-tabs-helper"
chmod 755 "$APP/bin/word-tabs-helper"
xattr -dr com.apple.quarantine "$APP/bin" 2>/dev/null || true
cp "$WORK/pkg/VERSION" "$APP/VERSION"
cp "$WORK/pkg/manifest.xml" "$APP/manifest.xml"

# Certificate (created once, trusted once).
CA="$("$APP/bin/word-tabs-helper" -init-certs)"
if ! security find-certificate -c "Word Tab Additions (this Mac only)" >/dev/null 2>&1; then
  say ""
  say "macOS will now ask for your password to trust the add-in's local certificate."
  security add-trusted-cert -r trustRoot -p ssl -k "$HOME/Library/Keychains/login.keychain-db" "$CA"
fi

# Run the helper at login and keep it running.
mkdir -p "$HOME/Library/LaunchAgents"
cat > "$PLIST" <<PL
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>$LABEL</string>
  <key>ProgramArguments</key>
  <array><string>$APP/bin/word-tabs-helper</string></array>
  <key>RunAtLoad</key><true/>
  <key>KeepAlive</key><true/>
  <key>ProcessType</key><string>Background</string>
  <key>StandardErrorPath</key><string>$APP/helper.log</string>
  <key>StandardOutPath</key><string>$APP/helper.log</string>
</dict>
</plist>
PL
launchctl bootstrap "gui/$(id -u)" "$PLIST"

for _ in $(seq 1 40); do
  curl -fs --cacert "$CA" "https://localhost:$PORT/api/info" >/dev/null 2>&1 && break
  sleep 0.25
done
if ! curl -fs --cacert "$CA" "https://localhost:$PORT/api/info" >/dev/null 2>&1; then
  say "The helper didn't start. Details: $APP/helper.log"
  exit 1
fi

# Keep a local copy of Microsoft's Office.js so the add-in also works offline.
for f in office.js word-mac-16.00.js en-us/office_strings.js; do
  curl -fs --cacert "$CA" "https://localhost:$PORT/office/$f" -o /dev/null || true
done

# Add the add-in to Word. Word keeps add-ins in its own private folder; if macOS
# doesn't let this Terminal write there, Word writes the file itself.
install_manifest() {
  mkdir -p "$WEF" 2>/dev/null && cp "$APP/manifest.xml" "$WEF/word-tab-additions.xml" 2>/dev/null
}
if ! install_manifest; then
  osascript - "$APP/manifest.xml" "$WEF/word-tab-additions.xml" >/dev/null <<'OSA'
on run argv
  set theText to read (POSIX file (item 1 of argv)) as «class utf8»
  tell application "Finder"
    set docs to (POSIX file ((POSIX path of (path to home folder)) & "Library/Containers/com.microsoft.Word/Data/Documents")) as alias
    if not (exists folder "wef" of docs) then make new folder at docs with properties {name:"wef"}
  end tell
  tell application "Microsoft Word"
    set d to make new document
    set content of text object of d to theText
    save as d file name (item 2 of argv) file format format text
    try
      close active document saving no
    end try
  end tell
end run
OSA
fi

say ""
say "Installed version $(cat "$APP/VERSION")."
say "Now quit Word completely (Word › Quit Word) and open it again."
say "Then click Tabs on the Home tab (first time: Home › Add-ins › Tabs)."
