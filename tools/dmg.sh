#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
image="ECAN-Logger-macos-universal.dmg"
work=$(mktemp -d)
mounted=false
cleanup() {
    if [[ "$mounted" == true ]]; then
        hdiutil detach "$work/volume" || return 1
    fi
    rm -rf -- "$work"
}
trap cleanup EXIT

# Stage separately so the Applications shortcut stays out of the ZIP.
ditto package "$work/stage"
ln -s /Applications "$work/stage/Applications"
hdiutil create -ov -volname "ECAN Logger" -srcfolder "$work/stage" -fs HFS+ -format UDZO "$image"
hdiutil verify "$image"
mkdir "$work/volume"
hdiutil attach -readonly -nobrowse -mountpoint "$work/volume" "$image"
mounted=true
app="$work/volume/ECAN Logger.app"
test "$(readlink "$work/volume/Applications")" = /Applications
test -x "$app/Contents/MacOS/ecan_logger"
codesign --verify --strict "$app"
lipo "$app/Contents/MacOS/ecan_logger" -verify_arch arm64 x86_64
for file in LICENSE THIRD_PARTY_NOTICES.md ECAN-Logger{,.en,.zh-CN}.pdf; do
    cmp "package/$file" "$work/volume/$file"
done
