#!/bin/bash
# Adds ?v=<version> to the add-in's own file links at publish time, so Word
# picks up updates right away instead of using an old cached copy.
set -e
V="${1:?version}"
DIR="${2:-addin}"
sed -i.bak -E "s#(from \"\./[a-z]+\.js)\"#\1?v=$V\"#g; s#import\(\"\./([a-z]+)\.js\"\)#import(\"./\1.js?v=$V\")#g" "$DIR"/src/*.js
sed -i.bak -E "s#(src|href)=\"(src/main\.js|taskpane\.css|vendor/jszip\.min\.js)\"#\1=\"\2?v=$V\"#g" "$DIR"/taskpane.html
rm -f "$DIR"/src/*.bak "$DIR"/*.bak
