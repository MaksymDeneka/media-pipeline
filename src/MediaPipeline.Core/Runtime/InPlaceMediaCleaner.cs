using System.ComponentModel;
using System.Runtime.InteropServices;
using MediaPipeline.Core.Configuration;
using MediaPipeline.Core.Media;

namespace MediaPipeline.Core.Runtime;

public sealed record MediaCleanFailure(string Path, string Error);

public sealed record MediaCleanPlan(IReadOnlyList<string> Files, IReadOnlyList<MediaCleanFailure> Failures);

public sealed record MediaCleanResult(
    int Cleaned,
    IReadOnlyList<string> OriginalFolders,
    IReadOnlyList<MediaCleanFailure> Failures);

public sealed class InPlaceMediaCleaner(FfmpegEngine engine, PipelineConfiguration configuration)
{
    public static MediaCleanPlan Plan(IEnumerable<string> selection)
    {
        var files = new HashSet<string>(StringComparer.Ordinal);
        var failures = new List<MediaCleanFailure>();
        var options = new EnumerationOptions
        {
            AttributesToSkip = FileAttributes.Hidden | FileAttributes.System | FileAttributes.ReparsePoint,
            IgnoreInaccessible = false,
        };

        foreach (var item in selection.Distinct(StringComparer.Ordinal))
        {
            try
            {
                var path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(item));
                var attributes = File.GetAttributes(path);
                if (attributes.HasFlag(FileAttributes.ReparsePoint)) { continue; }
                if (attributes.HasFlag(FileAttributes.Directory))
                {
                    foreach (var file in Directory.EnumerateFiles(path, "*", options))
                    {
                        if (IsMedia(file)) { files.Add(file); }
                    }
                }
                else if (IsMedia(path))
                {
                    files.Add(path);
                }
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException)
            {
                failures.Add(new MediaCleanFailure(item, exception.Message));
            }
        }

        return new MediaCleanPlan(files.Order(StringComparer.Ordinal).ToArray(), failures);
    }

    public async Task<MediaCleanResult> CleanAsync(
        IEnumerable<string> confirmedFiles,
        CancellationToken cancellationToken = default)
    {
        var timestamp = DateTime.Now.ToString("yyyy-MM-dd HHmmss");
        var suffix = Guid.NewGuid().ToString("N")[..8];
        var backupName = $"Media Pipeline Originals {timestamp} {suffix}";
        var originalFolders = new HashSet<string>(StringComparer.Ordinal);
        var failures = new List<MediaCleanFailure>();
        var cleaned = 0;

        foreach (var file in confirmedFiles.Distinct(StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                var sourcePath = Path.GetFullPath(file);
                RequireRegularMedia(sourcePath);
                var parent = Path.GetDirectoryName(sourcePath)!;
                var backup = Path.Combine(parent, backupName);
                var work = CreatePrivateDirectory(Path.Combine(parent, $".media-pipeline-{Guid.NewGuid():N}"));
                try
                {
                    await CleanFileAsync(sourcePath, work, backup, cancellationToken);
                    cleaned++;
                }
                finally
                {
                    DeleteDirectoryIfPossible(work, recursive: true);
                    if (Directory.Exists(backup))
                    {
                        // An empty folder can be left by a failed replacement.
                        DeleteDirectoryIfPossible(backup, recursive: false);
                        if (Directory.Exists(backup)) { originalFolders.Add(backup); }
                    }
                }
            }
            catch (Exception exception) when (
                exception is IOException or UnauthorizedAccessException or InvalidDataException or
                InvalidOperationException or ArgumentException)
            {
                failures.Add(new MediaCleanFailure(file, exception.Message));
            }
        }

        return new MediaCleanResult(cleaned, originalFolders.Order(StringComparer.Ordinal).ToArray(), failures);
    }

    private async Task CleanFileAsync(string sourcePath, string work, string backup, CancellationToken cancellationToken)
    {
        var source = await engine.PrepareAsync(sourcePath, cancellationToken);
        try
        {
            if (source.IsAudioWithCoverArt)
            {
                throw new InvalidDataException("Standalone audio has no cleaning preset.");
            }

            var presetName = source.DetectedKind == "image" ? "image-clean" : "video-clean";
            var preset = configuration.Presets.FirstOrDefault(candidate =>
                candidate.Name.Equals(presetName, StringComparison.OrdinalIgnoreCase))
                ?? throw new InvalidOperationException($"The {presetName} preset is missing.");
            var seed = MediaTransformSeed.Derive(source.SourceHash, 0);
            var variant = source.DetectedKind == "image"
                ? await engine.CreateImageVariantAsync(source, work, preset, seed, 0, cancellationToken, work)
                : await engine.CreateVideoVariantAsync(
                    source.ProcessingPath, work, preset,
                    await engine.DurationAsync(source.ProcessingPath, cancellationToken),
                    new FileInfo(source.ProcessingPath).Length,
                    seed, 0, source.SourceHash, cancellationToken);

            var sourceExtension = Path.GetExtension(sourcePath);
            var outputExtension = Path.GetExtension(variant.Path).ToLowerInvariant();
            var sameFormat = sourceExtension.Equals(outputExtension, StringComparison.OrdinalIgnoreCase) ||
                (sourceExtension.Equals(".jpeg", StringComparison.OrdinalIgnoreCase) && outputExtension == ".jpg");
            var destination = sameFormat ? sourcePath : Path.ChangeExtension(sourcePath, outputExtension);
            RequireRegularMedia(sourcePath);
            var currentHash = await MediaTransformSeed.HashFileAsync(sourcePath, cancellationToken);
            if (currentHash != source.SourceHash)
            {
                throw new IOException("The original changed while it was being cleaned.");
            }

            cancellationToken.ThrowIfCancellationRequested();
            var original = Path.Combine(CreatePrivateDirectory(backup), Path.GetFileName(sourcePath));
            if (!OperatingSystem.IsWindows())
            {
                File.SetUnixFileMode(variant.Path, File.GetUnixFileMode(sourcePath));
            }
            if (sameFormat)
            {
                // The replacement and retained original are on the source volume.
                File.Replace(variant.Path, sourcePath, original);
                return;
            }

            // Publish without overwriting a sibling. If archiving fails after this
            // point, both the original and the valid new file are still accessible.
            PublishNewFile(variant.Path, destination);
            try
            {
                File.Move(sourcePath, original);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                throw new IOException(
                    $"Saved “{Path.GetFileName(destination)}”, but could not move the original. {exception.Message}",
                    exception);
            }
        }
        finally
        {
            FfmpegEngine.RemoveTemporarySource(source);
        }
    }

    private static bool IsMedia(string path) =>
        !Path.GetExtension(path).Equals(".m4a", StringComparison.OrdinalIgnoreCase) &&
        MediaClassifier.Classify(path) is MediaKind.Image or MediaKind.Video;

    private static void PublishNewFile(string staged, string destination)
    {
        if (OperatingSystem.IsWindows())
        {
            File.Move(staged, destination);
            return;
        }

        // Unix File.Move can check for a missing destination and then overwrite a
        // sibling created before its rename. Use a single exclusive filesystem call.
        const uint renameExclusive = 0x00000004;
        var result = OperatingSystem.IsMacOS()
            ? RenameMac(staged, destination, renameExclusive)
            : LinkLinux(staged, destination); // The staging folder is removed after publication.
        if (result == 0) { return; }

        const int alreadyExists = 17;
        var error = Marshal.GetLastPInvokeError();
        var fileName = Path.GetFileName(destination);
        if (error == alreadyExists)
        {
            throw new IOException($"“{fileName}” already exists.");
        }
        throw new IOException($"Could not save “{fileName}”. {new Win32Exception(error).Message}");
    }

    [DllImport("/usr/lib/libSystem.B.dylib", EntryPoint = "renamex_np", SetLastError = true)]
    private static extern int RenameMac(
        [MarshalAs(UnmanagedType.LPUTF8Str)] string source,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string destination,
        uint flags);

    [DllImport("libc.so.6", EntryPoint = "link", SetLastError = true)]
    private static extern int LinkLinux(
        [MarshalAs(UnmanagedType.LPUTF8Str)] string source,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string destination);

    private static void RequireRegularMedia(string path)
    {
        var attributes = File.GetAttributes(path);
        if (!IsMedia(path) || (attributes & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0)
        {
            throw new IOException("The selection is no longer a supported media file.");
        }
    }

    private static string CreatePrivateDirectory(string path)
    {
        if (OperatingSystem.IsWindows())
        {
            Directory.CreateDirectory(path);
        }
        else
        {
            Directory.CreateDirectory(path, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        }
        return path;
    }

    private static void DeleteDirectoryIfPossible(string path, bool recursive)
    {
        try
        {
            Directory.Delete(path, recursive);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
        }
    }
}
