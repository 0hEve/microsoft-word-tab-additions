#!/bin/bash
# Installs the "Tabs" add-in into Microsoft Word for Mac.
# Usage: curl -fsSL https://0heve.github.io/microsoft-word-tab-additions/install.sh | bash
set -e
URL="https://0heve.github.io/microsoft-word-tab-additions/manifest.xml"
DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
FILE="$DIR/word-tab-additions.xml"
TMP="$(mktemp -t word-tabs).xml"

echo "Downloading the add-in…"
curl -fsSL "$URL" -o "$TMP"

# Word keeps its add-ins in its own private folder. Most of the time we can write there
# directly; if macOS blocks that, we ask Finder to do it (you may be asked to allow this).
if mkdir -p "$DIR" 2>/dev/null && cp "$TMP" "$FILE" 2>/dev/null; then
  :
else
  osascript >/dev/null <<OSA
tell application "Finder"
  set docs to (POSIX file "$HOME/Library/Containers/com.microsoft.Word/Data/Documents") as alias
  if not (exists folder "wef" of docs) then make new folder at docs with properties {name:"wef"}
  set dest to (folder "wef" of docs)
  set f to duplicate ((POSIX file "$TMP") as alias) to dest with replacing
  set name of f to "word-tab-additions.xml"
end tell
OSA
fi
rm -f "$TMP"

echo ""
echo "Done. Now:"
echo "  1. Quit Word completely (Word › Quit Word) and open it again."
echo "  2. Click the Tabs button on the Home tab, at the right end of the ribbon."
echo "     (If it isn't there: Home › Add-ins › Tabs.)"
