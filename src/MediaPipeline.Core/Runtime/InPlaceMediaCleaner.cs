using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using MediaPipeline.Core.Configuration;
using MediaPipeline.Core.IO;
using MediaPipeline.Core.Media;

namespace MediaPipeline.Core.Runtime;

public sealed record MediaCleanFailure(string Path, string Error);

public sealed record MediaCleanSource(string Path, string Hash);

public sealed record MediaCleanPlan(IReadOnlyList<MediaCleanSource> Files, IReadOnlyList<MediaCleanFailure> Failures);

public sealed record MediaCleanResult(int Cleaned, IReadOnlyList<MediaCleanFailure> Failures);

public sealed class InPlaceMediaCleaner(FfmpegEngine engine, PipelineConfiguration configuration)
{
    private const string ClaimedOriginal = "original";

    public static async Task<MediaCleanPlan> PlanAsync(
        IEnumerable<string> selection, bool expandFolders = true, CancellationToken cancellationToken = default)
    {
        var files = new Dictionary<string, FileStamp>(StringComparer.Ordinal);
        var failures = new List<MediaCleanFailure>();
        var options = new EnumerationOptions
        {
            AttributesToSkip = FileAttributes.Hidden | FileAttributes.System | FileAttributes.ReparsePoint,
            IgnoreInaccessible = false,
        };

        foreach (var item in selection.Distinct(StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                var path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(item));
                var attributes = File.GetAttributes(path);
                if (attributes.HasFlag(FileAttributes.ReparsePoint)) { continue; }
                if (attributes.HasFlag(FileAttributes.Directory))
                {
                    if (!expandFolders)
                    {
                        failures.Add(new MediaCleanFailure(path, "The selected file is now a folder."));
                        continue;
                    }
                    foreach (var file in Directory.EnumerateFiles(path, "*", options))
                    {
                        Capture(file);
                    }
                }
                else
                {
                    Capture(path);
                }
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException)
            {
                failures.Add(new MediaCleanFailure(item, exception.Message));
            }
        }

        var sources = new List<MediaCleanSource>();
        foreach (var (file, stamp) in files.OrderBy(pair => pair.Key, StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                RequireRegularMedia(file);
                if (stamp.Length > MediaTransformPlanner.MaxVideoSourceBytes)
                {
                    throw new IOException("The file exceeds the pipeline's media size limit.");
                }
                VerifyStamp(file, stamp);
                var hash = await MediaTransformSeed.HashFileAsync(file, cancellationToken);
                VerifyStamp(file, stamp);
                sources.Add(new MediaCleanSource(file, hash));
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                failures.Add(new MediaCleanFailure(file, exception.Message));
            }
        }
        return new MediaCleanPlan(sources, failures);

        void Capture(string path)
        {
            if (!IsMedia(path) || files.ContainsKey(path)) { return; }
            try
            {
                files.Add(path, FileStamp.Read(path));
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                failures.Add(new MediaCleanFailure(path, exception.Message));
            }
        }
    }

    private static void VerifyStamp(string path, FileStamp stamp)
    {
        if (FileStamp.Read(path) != stamp)
        {
            throw new IOException("The file changed while Finder's selection was being read.");
        }
    }

    private sealed record FileStamp(long Length, DateTime CreatedUtc, DateTime ModifiedUtc)
    {
        public static FileStamp Read(string path)
        {
            var file = new FileInfo(path);
            return new FileStamp(file.Length, file.CreationTimeUtc, file.LastWriteTimeUtc);
        }
    }

    public async Task<MediaCleanResult> CleanAsync(
        IEnumerable<MediaCleanSource> files,
        CancellationToken cancellationToken = default)
    {
        var failures = new List<MediaCleanFailure>();
        var cleaned = 0;

        foreach (var file in files.DistinctBy(file => file.Path, StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                var sourcePath = file.Path;
                RequireRegularMedia(sourcePath);
                var parent = Path.GetDirectoryName(sourcePath)!;
                var work = CreatePrivateDirectory(Path.Combine(parent, $".media-pipeline-{Guid.NewGuid():N}"));
                try
                {
                    await CleanFileAsync(file, work, cancellationToken);
                    cleaned++;
                }
                finally
                {
                    // A source that could not be restored must survive cleanup.
                    if (!Path.Exists(Path.Combine(work, ClaimedOriginal)))
                    {
                        DeleteDirectoryIfPossible(work);
                    }
                }
            }
            catch (Exception exception) when (
                exception is IOException or UnauthorizedAccessException or InvalidDataException or
                InvalidOperationException or ArgumentException)
            {
                failures.Add(new MediaCleanFailure(file.Path, exception.Message));
            }
        }

        return new MediaCleanResult(cleaned, failures);
    }

    private async Task CleanFileAsync(MediaCleanSource file, string work, CancellationToken cancellationToken)
    {
        var sourcePath = file.Path;
        var source = await engine.PrepareAsync(sourcePath, cancellationToken);
        try
        {
            if (source.SourceHash != file.Hash)
            {
                throw new IOException("The file changed after the Finder action started.");
            }
            if (source.IsAudioWithCoverArt)
            {
                throw new InvalidDataException("Standalone audio has no cleaning preset.");
            }
            if (source.IsAnimatedImage)
            {
                throw new InvalidDataException("The Image Clean preset would discard the animation.");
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

            RequireRegularMedia(sourcePath);
            cancellationToken.ThrowIfCancellationRequested();
            if (!OperatingSystem.IsWindows())
            {
                File.SetUnixFileMode(variant.Path, File.GetUnixFileMode(sourcePath));
            }
            var destination = PublishVariant(variant.Path, Path.GetDirectoryName(sourcePath)!);
            try
            {
                await RetireOriginalAsync(source, work, cancellationToken);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                throw new IOException(
                    $"Saved “{Path.GetFileName(destination)}”, but could not remove the original. {exception.Message}",
                    exception);
            }
        }
        finally
        {
            FfmpegEngine.RemoveTemporarySource(source);
        }
    }

    private static string PublishVariant(string staged, string parent)
    {
        var destination = Path.Combine(parent, Path.GetFileName(staged));
        var extension = Path.GetExtension(staged);
        for (var attempt = 0; attempt < 10; attempt++)
        {
            if (TryPublishNewFile(staged, destination)) { return destination; }
            destination = OutputNameGenerator.NewFilePath(parent, extension);
        }
        throw new IOException("Could not reserve a name for the cleaned file.");
    }

    private static async Task RetireOriginalAsync(
        PreparedSource source, string work, CancellationToken cancellationToken)
    {
        // Take the exact file from the source path before checking its bytes. A
        // later replacement at the source path is independent of this claim.
        var claimed = Path.Combine(work, ClaimedOriginal);
        File.Move(source.SourcePath, claimed);
        try
        {
            var attributes = File.GetAttributes(claimed);
            if ((attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0)
            {
                throw new IOException("The original changed while it was being cleaned.");
            }

            await using var lease = new FileStream(
                claimed, FileMode.Open, FileAccess.Read, FileShare.None, bufferSize: 1 << 20, useAsync: true);
            var hash = Convert.ToHexString(await SHA256.HashDataAsync(lease, cancellationToken));
            if (!hash.Equals(source.SourceHash, StringComparison.OrdinalIgnoreCase))
            {
                throw new IOException("The original changed while it was being cleaned.");
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (OperatingSystem.IsWindows()) { await lease.DisposeAsync(); }
            File.Delete(claimed);
        }
        catch
        {
            try
            {
                if (!TryPublishNewFile(claimed, source.SourcePath))
                {
                    throw new IOException("The original path is now in use.");
                }
                File.Delete(claimed);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                throw new IOException($"The unmodified original is at '{claimed}'. {exception.Message}", exception);
            }
            throw;
        }
    }

    private static bool IsMedia(string path) =>
        !Path.GetExtension(path).Equals(".m4a", StringComparison.OrdinalIgnoreCase) &&
        MediaClassifier.Classify(path) is MediaKind.Image or MediaKind.Video;

    private static bool TryPublishNewFile(string staged, string destination)
    {
        if (OperatingSystem.IsWindows())
        {
            try
            {
                File.Move(staged, destination);
                return true;
            }
            catch (IOException) when (Path.Exists(destination))
            {
                return false;
            }
        }

        // Unix File.Move can check for a missing destination and then overwrite a
        // sibling created before its rename. Use a single exclusive filesystem call.
        const uint renameExclusive = 0x00000004;
        var result = OperatingSystem.IsMacOS()
            ? RenameMac(staged, destination, renameExclusive)
            : LinkLinux(staged, destination); // The staging folder is removed after publication.
        if (result == 0) { return true; }

        const int alreadyExists = 17;
        var error = Marshal.GetLastPInvokeError();
        if (error == alreadyExists) { return false; }
        throw new IOException($"Could not save “{Path.GetFileName(destination)}”. {new Win32Exception(error).Message}");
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

    private static void DeleteDirectoryIfPossible(string path)
    {
        try
        {
            Directory.Delete(path, recursive: true);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
        }
    }
}
