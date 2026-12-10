using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeForge.Internal;

/// <summary>
/// Replaces a destination file only after a complete document has been written to a temporary sibling.
/// </summary>
internal static class AtomicFile
{
    /// <summary>
    /// Writes a document to a temporary file in the destination directory and moves it over <paramref name="path"/>
    /// once the writer has finished. On failure or cancellation the temporary file is deleted and the destination is left untouched.
    /// </summary>
    /// <param name="path">The destination path. Must already have passed <see cref="PathGuard.Validate"/>.</param>
    /// <param name="writeAsync">Writes the complete document to the stream it is given.</param>
    /// <param name="cancellationToken">Checked before the file system is touched and again before the destination is replaced.</param>
    /// <returns>A task that completes when the destination has been replaced.</returns>
    /// <exception cref="OperationCanceledException"><paramref name="cancellationToken"/> was cancelled; the destination is unchanged.</exception>
    /// <exception cref="IOException">The temporary file could not be created or moved.</exception>
    internal static async Task WriteAsync(string path, Func<Stream, Task> writeAsync, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var fullPath = Path.GetFullPath(path);
        var directory = Path.GetDirectoryName(fullPath)!;
        var tempPath = Path.Combine(directory, $".{Path.GetFileName(fullPath)}.{Guid.NewGuid():N}.tmp");

        try
        {
            await using (var stream = new FileStream(
                tempPath,
                FileMode.CreateNew,
                FileAccess.ReadWrite,
                FileShare.None,
                bufferSize: 4096,
                useAsync: true))
            {
                await writeAsync(stream).ConfigureAwait(false);
            }

            cancellationToken.ThrowIfCancellationRequested();
            File.Move(tempPath, fullPath, overwrite: true);
        }
        finally
        {
            if (File.Exists(tempPath))
                File.Delete(tempPath);
        }
    }
}
