#!/bin/zsh
set -euo pipefail

script_dir=${0:A:h}
repo_root=${script_dir:h}
app="$repo_root/artifacts/Media Pipeline.app"
worker="$app/Contents/Helpers/media-pipeline-worker"
main="$app/Contents/MacOS/MediaPipelineMac"

if [[ ! -d "$app" ]]; then
    echo "App bundle not found. Run tools/Build-MacApp.sh first."
    exit 1
fi

scratch=$(mktemp -d)
trap 'rm -rf "$scratch"' EXIT

plutil -lint "$app/Contents/Info.plist"
workflow="$app/Contents/Resources/Clean Media in Place.workflow/Contents"
plutil -lint "$workflow/Info.plist" "$workflow/document.wflow"
test "$(/usr/libexec/PlistBuddy -c 'Print :NSServices:0:NSMessage' "$workflow/Info.plist")" = runWorkflowAsService
test "$(/usr/libexec/PlistBuddy -c 'Print :actions:0:action:ActionParameters:inputMethod' "$workflow/document.wflow")" = 1
codesign --verify --deep --strict --verbose=2 "$app"
test -x "$main"
test -x "$worker"
test -f "$app/Contents/Resources/AppIcon.icns"
test -f "$app/Contents/Resources/default-config.ini"
root_entry_count=$(find "$app" -mindepth 1 -maxdepth 1 -print | wc -l | tr -d ' ')
if [[ "$root_entry_count" != "1" ]] || [[ ! -d "$app/Contents" ]]; then
    echo "The application root must contain only Contents."
    exit 1
fi
"$main" --check-resources

codesign -d --entitlements :- "$worker" > "$scratch/worker-entitlements.plist" 2>/dev/null
if [[ "$(/usr/libexec/PlistBuddy -c 'Print :com.apple.security.cs.allow-jit' \
    "$scratch/worker-entitlements.plist")" != "true" ]]; then
    echo "The worker is missing its required JIT entitlement."
    exit 1
fi

sed "s|PipelineRoot = ~/MediaPipeline|PipelineRoot = $scratch/root|" \
    "$repo_root/macos-app/Sources/MediaPipelineMac/Resources/default-config.ini" \
    > "$scratch/config.ini"

"$worker" check --config "$scratch/config.ini"
printf 'queue smoke test' > "$scratch/saved.jpg"
"$worker" queue-media --config "$scratch/config.ini" --file "$scratch/saved.jpg" \
    --copies 3 --preset image-bulk --workspace LC
request_count=$(find "$scratch/root/LC/image-bulk/requests" -name request.json | wc -l | tr -d ' ')
if [[ "$request_count" != "1" ]]; then
    echo "The bundled worker did not persist the media request."
    exit 1
fi

cleanup_folder="$scratch/Finder selection"
mkdir "$cleanup_folder"
sips -s format png "$app/Contents/Resources/AppIcon.icns" --out "$cleanup_folder/Source.png" >/dev/null
"$worker" clean-media --config "$scratch/config.ini" -- "$cleanup_folder"
outputs=("$cleanup_folder"/IMG_[0-9][0-9][0-9][0-9].PNG(N.))
if (( ${#outputs} != 1 )) || [[ ! -s "${outputs[1]}" ]] || \
    [[ "$(find "$cleanup_folder" -mindepth 1 -maxdepth 1 | wc -l | tr -d ' ')" != 1 ]]; then
    echo "Finder cleanup must leave exactly one cleaned image with no source or backup." >&2
    exit 1
fi
echo "macOS package checks passed."
