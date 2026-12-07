#!/bin/zsh
set -euo pipefail

app="/Applications/Media Pipeline.app"
source_workflow="$app/Contents/Resources/Clean Media in Place.workflow"
services="$HOME/Library/Services"
installed_workflow="$services/Clean Media in Place.workflow"

plutil -lint "$source_workflow/Contents/Info.plist" "$source_workflow/Contents/document.wflow"
if [[ -e "$installed_workflow" ]] &&
    [[ "$(/usr/libexec/PlistBuddy -c 'Print :CFBundleIdentifier' "$installed_workflow/Contents/Info.plist")" != com.heatup.mediapipeline.finder-clean ]]; then
    echo "A different Quick Action is already named Clean Media in Place."
    exit 1
fi

mkdir -p "$services"
ditto "$source_workflow" "$installed_workflow"
/System/Library/CoreServices/pbs -update
echo "Installed Finder Quick Action: Clean Media in Place."
