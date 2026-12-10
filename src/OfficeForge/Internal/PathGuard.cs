using System.IO;

namespace OfficeForge.Internal;

/// <summary>
/// Shared argument checks for file paths passed to readers and writers.
/// </summary>
internal static class PathGuard
{
    /// <summary>
    /// Rejects null, empty, or platform-invalid paths. Relative paths and <c>.</c>/<c>..</c>
    /// segments are allowed; restricting where files may be written is the caller's responsibility.
    /// </summary>
    /// <param name="path">The path to check.</param>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="ArgumentException"><paramref name="path"/> is empty or contains characters invalid in a path.</exception>
    internal static void Validate(string path)
    {
        ArgumentException.ThrowIfNullOrEmpty(path, nameof(path));

        if (path.IndexOfAny(Path.GetInvalidPathChars()) >= 0)
        {
            throw new ArgumentException("The path contains invalid characters.", nameof(path));
        }
    }
}
