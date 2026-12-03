#!/bin/bash
# Removes "Tabs for Microsoft Word" from this Mac. Your documents are not changed.
LABEL="com.wordtabadditions.helper"
APP="$HOME/Library/Application Support/WordTabAdditions"
launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null
rm -f "$HOME/Library/LaunchAgents/$LABEL.plist"
security delete-certificate -c "Word Tab Additions (this Mac only)" "$HOME/Library/Keychains/login.keychain-db" >/dev/null 2>&1
rm -rf "$APP"
rm -f "$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/word-tab-additions.xml" 2>/dev/null
echo "Removed. Restart Word to finish."
echo "(If Word still lists Tabs, delete word-tab-additions.xml in"
echo " ~/Library/Containers/com.microsoft.Word/Data/Documents/wef)"
