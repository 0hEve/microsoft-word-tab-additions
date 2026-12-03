#!/bin/bash
# Removes the "Tabs" add-in from Microsoft Word for Mac. Your documents are not changed.
FILE="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/word-tab-additions.xml"
rm -f "$FILE" 2>/dev/null || osascript -e "tell application \"Finder\" to delete (POSIX file \"$FILE\" as alias)" >/dev/null
echo "Removed. Restart Word to finish."
