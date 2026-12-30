# Media Pipeline for macOS

The macOS client combines the selected native sidebar window with a compact menu bar panel. It
uses SwiftUI for the interface and the self-contained C# worker for queue processing, media
conversion, archiving, and uploads. PowerShell is not part of the Mac runtime.

## What is included

- Native Activity, Saved Media, Profiles, Uploads, Presets, and Settings views
- Menu bar status, live progress, pause, restart, logs, and quick access to the main window
- Apple VideoToolbox detection with libx264 fallback
- Failure notifications through macOS Notification Center
- Start at Login through `SMAppService`
- Pause and resume globally or per lane, clean stop, restart, and failed-file requeue
- Job zip creation and Zip and Upload
- Resumable chunked uploads with progress and cancellation
- An editable INI configuration that preserves preset inheritance
- A self-contained Apple silicon worker inside the app bundle

The app supports macOS 13 or newer on Apple silicon. The source is a Swift package, so it can be
opened directly in Xcode by opening `macos-app/Package.swift`.

**Quit Media Pipeline** or **Cmd+Q** stops the worker, active uploads, and their child
processes before the app exits. Unfinished requests stay queued for the next launch.
Closing the window keeps the app available in the menu bar.

HDR videos, including iPhone Dolby Vision clips with an HLG base layer, are converted to
BT.709 SDR before H.264 encoding. This prevents pale colors when a destination interprets
HDR pixels as SDR. The worker prefers Homebrew's `ffmpeg-full`, which includes the required
`zscale` and `tonemap` filters. `Install-MacDependencies.sh` installs it alongside regular FFmpeg.

## Clean media in Finder

Right-click a folder or selected files in Finder and choose **Quick Actions → Clean Media in Place**.
The action runs the saved **Image Clean** and **Video Clean** presets on supported images and
videos. It reads visible files directly inside selected folders. It also works when a preset's
folder watcher is disabled. Video Clean in Finder accepts videos larger than 2 GiB.

Each cleaned file gets the pipeline's usual `IMG_####` name and output extension in the source
folder. The action removes the source after the worker has written and validated its replacement.
It runs without Media Pipeline dialogs and keeps no backup copies on success. It skips images
whose animation would be lost and files that changed after the action started. The run summary
and any errors go to
`~/Library/Logs/Media Pipeline/Finder Quick Action.log`.

After installing the app in Applications, run `zsh tools/Install-MacFinderAction.sh` once to add
the Finder action to your account. Finder's **Quick Actions → Customize…** lists actions you can enable.

The workflow in your Services folder supplies the Finder action. Current dev builds have no
Finder service of their own. A dev bundle built before the standalone workflow can still add a
second action that keeps originals. Quit that dev app and run
`zsh tools/Remove-MacLegacyFinderService.sh "/path/to/old/Media Pipeline.app"` to remove its old
service and keep the bundle usable. Rebuild dev bundles from current source for future testing.

## Saved media

Open **Saved Media** and choose **Save Media…** to keep images or videos in the app's library.
Select an item, enter a whole number from 1 to 9999, choose a workspace and preset, and click
**Make Copies**. The worker starts if needed. Activity shows progress and provides the usual
archive, upload, and retry actions.

Press **Space** on the selected item to open Quick Look. **Command-click** an item to make one
processed copy with the current preset and put it on the clipboard. The item shows progress
and confirms when the copy is ready. Drag the confirmation badge to attach the file directly.

Switch between **Tiles** and **List** using the layout picker. Search by filename, filter by media
type, and sort by the date saved, name, or file size. The app remembers your layout and sort order.

Click **+** to create a tab. **Save Media…** adds files to the current tab, and **Move to Tab**
organizes files already in Saved Media. Imports skip files whose contents already exist in any tab.

Click **Output Folder** next to **Make Copies** to open the selected workspace and preset's
`output` folder in Finder, for example `general/video-clean/output`. The app creates the folder
if it does not exist yet.

Each run uses the selected preset's saved image or video transformations, normalization,
metadata removal, output grouping, and manifest settings. The entered amount is the exact
number of outputs. Alternating counts are disabled for that run, and set presets use one set.
The preset configuration stays unchanged. Save pending preset changes before making copies.

The app copies saved originals into
`~/Library/Application Support/Media Pipeline/saved-media`. You can move or delete the file
you imported and keep using its saved copy. **Remove** moves the library entry to Trash.
Already queued runs keep their own source copies and continue independently.

Requests wait in `<workspace>/<preset>/requests` under the pipeline root. Pausing or stopping
keeps unfinished requests for the next run. Failed requests retain their source and copy count
in `requests-failed`; Retry in Activity queues them again with that amount.

## Profile pairs

In **Profiles**, click **Add Pair…**, give the pair a name, and pick an avatar and banner
from Saved Media. Use **Tiles**, **List**, or **Cards** to change the layout. Profiles uses the
same tabs as Saved Media. Existing pairs start in **Library**. Use **Move to Tab** in the pair's
menu to organize them.

Select either image and press **Space** to open Quick Look. Command-click an image to make one
fresh copy with the selected preset and workspace. When its outline turns green, drag the image
into an upload area. You can also paste the processed file from the clipboard when the badge
says **Copied**.

## Build the app on the Mac

Install Xcode's command-line tools and the .NET 8 SDK first. Then, from the repository root:

```zsh
zsh tools/Install-MacDependencies.sh
zsh tools/Build-MacApp.sh
zsh tools/Test-MacPackage.sh
```

The build creates:

```text
artifacts/Media Pipeline.app
artifacts/Media-Pipeline-macos-arm64.zip
```

The default build uses an ad-hoc signature for local use. To sign it with a Developer ID, provide
the identity below. Public distribution would also require Apple's notarization step.

```zsh
SIGN_IDENTITY="Developer ID Application: Your Name (TEAMID)" zsh tools/Build-MacApp.sh
```

Install and open the local build with:

```zsh
ditto "artifacts/Media Pipeline.app" "/Applications/Media Pipeline.app"
open "/Applications/Media Pipeline.app"
```

Start at Login works after the app is installed in `/Applications`. macOS asks for notification
permission the first time the app starts.

## Files and folders

The app keeps its editable configuration here:

```text
~/Library/Application Support/Media Pipeline/config.ini
```

Media defaults to `~/MediaPipeline`. Each workspace contains its presets:

```text
~/MediaPipeline/LC/bulk/input
~/MediaPipeline/LC/bulk/output
~/MediaPipeline/LC/bulk/original
~/MediaPipeline/LC/bulk/failed
~/MediaPipeline/LC/sync
```

The worker creates the complete folder structure on first launch. To move existing media from
Windows, copy the contents of the Windows pipeline root into `~/MediaPipeline` while preserving
this workspace-first layout. Copy any custom preset values into the Mac app's Settings and
Presets views, or replace its `config.ini` and change `PipelineRoot` to `~/MediaPipeline`.

## External tools

`Install-MacDependencies.sh` installs FFmpeg, FFprobe, ExifTool, and rclone with Homebrew. SSH is
provided by macOS. The worker looks in its bundle, `PATH`, `/opt/homebrew/bin`, and
`/usr/local/bin`, so it also works when Finder launches the app with a minimal shell environment.

HEIC photos are decoded to a temporary lossless PNG with macOS's built-in `sips` before
processing. This assembles tiled iPhone photos and applies their orientation. Outputs remain
JPEG, retain the complete image dimensions, and the temporary PNG is removed after the job.
On other platforms, tiled HEIF photos require libheif's `heif-convert` in `PATH` or bundled tools.

Uploads still target the configured remote Windows host. The SFTP staging path and the Windows
assembly path are separate settings because the two sides use different path syntax. A path such
as `~/.ssh/key-name` is expanded to the current Mac user's home folder by the worker.

When `DeleteAfterUpload` is enabled, the worker first verifies the assembled remote file and
releases a stable local source path to the app. The app then uses Finder's native Trash operation
instead of permanently deleting the source. If Trash cannot accept the file, the upload remains
complete, the app restores the source to its original name or a noncolliding `upload-retry` name,
and the Uploads view reports the cleanup error and retained path.

On a new Mac, copy the existing rclone configuration and SSH key before uploading:

```zsh
mkdir -p ~/.config/rclone ~/.ssh
cp /path/from/old-machine/rclone.conf ~/.config/rclone/rclone.conf
cp /path/from/old-machine/your-private-key ~/.ssh/your-private-key
chmod 600 ~/.ssh/your-private-key
rclone listremotes
ssh -i ~/.ssh/your-private-key -p 2222 jj2 exit
```

The default configuration expects an rclone remote named `jj2`. Change `RemoteName`,
`RemoteSshHost`, `RemoteSshPort`, and `RemoteSshKeyFile` in Settings if your names differ. The SSH
probe must use the same host and port as those settings. Private keys and rclone credentials are
never copied into the app bundle.

## Verification boundary

The C# core and integration suites, Windows build, native parity harness, and cross-runtime publish
are runnable from Windows. SwiftUI and the final `.app` bundle require Apple's SDK and are verified
by `swift test`, `plutil`, `codesign`, and a bundled-worker check inside `Build-MacApp.sh` and
`Test-MacPackage.sh` on the Mac.

With Command Line Tools alone, `Build-MacApp.sh` runs the standalone saved-media self-test
instead of the XCTest suite. Full Mac unit tests require Xcode. The standalone check covers
library persistence, independent originals, invalid imports, corrupt entries, and queue arguments.
If the selected SDK is missing the `SwiftUIMacros` plugin, choose an installed compatible SDK
for the build, for example:

```zsh
SDKROOT=/Library/Developer/CommandLineTools/SDKs/MacOSX26.5.sdk zsh tools/Build-MacApp.sh
```
