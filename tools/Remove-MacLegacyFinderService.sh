#!/bin/zsh
set -euo pipefail

if [[ $# != 1 ]]; then
    echo "Usage: zsh tools/Remove-MacLegacyFinderService.sh <old dev app bundle>" >&2
    exit 2
fi

app=${1:A}
info="$app/Contents/Info.plist"
plist_buddy=/usr/libexec/PlistBuddy
lsregister=/System/Library/Frameworks/CoreServices.framework/Frameworks/LaunchServices.framework/Support/lsregister

if [[ "$app" == /Applications/* || "$app" == "$HOME/Applications/"* || \
    "$("$plist_buddy" -c 'Print :CFBundleIdentifier' "$info")" != com.heatup.mediapipeline ]]; then
    echo "Select the old Media Pipeline dev bundle." >&2
    exit 1
fi

if ! "$plist_buddy" -c 'Print :NSServices' "$info" >/dev/null 2>&1; then
    echo "This dev bundle already has no Finder service."
    exit 0
fi

if [[ "$("$plist_buddy" -c 'Print :NSServices:0:NSMessage' "$info")" != cleanMedia ]] || \
    "$plist_buddy" -c 'Print :NSServices:1' "$info" >/dev/null 2>&1 || \
    ! codesign -dv "$app" 2>&1 | /usr/bin/grep -Fx 'Signature=adhoc' >/dev/null; then
    echo "Expected an ad-hoc dev bundle with only the legacy cleanMedia service." >&2
    exit 1
fi

if ps -axo comm= | /usr/bin/grep -Fx "$app/Contents/MacOS/MediaPipelineMac" >/dev/null; then
    echo "Quit the old dev app before updating its bundle." >&2
    exit 1
fi

scratch=$(mktemp -d "${TMPDIR:-/tmp}/media-pipeline-legacy.XXXXXXXX")
staged="$scratch/${app:t}"
backup="$scratch/Original.app"
cleanup() {
    if [[ -d "$backup" && ! -d "$app" ]]; then
        mv "$backup" "$app" || { echo "Original bundle is at $backup" >&2; return; }
    fi
    rm -rf "$scratch"
}
trap cleanup EXIT

ditto "$app" "$staged"
plutil -remove NSServices "$staged/Contents/Info.plist"
codesign --force --sign - --preserve-metadata=identifier,entitlements,flags "$staged"
codesign --verify --deep --strict "$staged"

# Launch Services reports kLSApplicationNotFoundErr for an already unregistered bundle.
if ! unregister_output=$("$lsregister" -u "$app" 2>&1) && [[ "$unregister_output" != *': -10814'* ]]; then
    echo "$unregister_output" >&2
    exit 1
fi
mv "$app" "$backup"
mv "$staged" "$app"
"$lsregister" -f "$app"
/System/Library/CoreServices/pbs -update
echo "Removed the legacy Finder service from $app"
