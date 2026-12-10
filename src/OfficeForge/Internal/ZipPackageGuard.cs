using System.IO;
using System.IO.Compression;

namespace OfficeForge.Internal;

/// <summary>
/// Zip-bomb guard shared by the OpenXML readers. Enforces <see cref="ReaderOptions"/> limits against the
/// zip central directory before the package is parsed.
/// </summary>
internal static class ZipPackageGuard
{
    private const int CopyBufferSize = 81_920;

    /// <summary>
    /// Copies a non-seekable package into a seekable <see cref="MemoryStream"/> so it can be validated.
    /// </summary>
    /// <param name="source">The non-seekable package stream. It is read to the end but not disposed.</param>
    /// <param name="options">The limits to enforce. <see cref="ReaderOptions.MaxUncompressedSize"/> bounds the copied byte count.</param>
    /// <returns>A new stream positioned at 0 that holds the full package.</returns>
    /// <exception cref="DocumentTooLargeException">The source holds more bytes than <see cref="ReaderOptions.MaxUncompressedSize"/>. Reading stops at the first byte over the limit.</exception>
    internal static MemoryStream BufferBounded(Stream source, ReaderOptions options)
    {
        var buffer = new MemoryStream();
        var chunk = new byte[CopyBufferSize];
        long limit = options.MaxUncompressedSize;
        long total = 0;
        int read;

        while ((read = source.Read(chunk, 0, chunk.Length)) > 0)
        {
            total += read;
            if (limit > 0 && total > limit)
            {
                throw new DocumentTooLargeException(
                    $"Document exceeds maximum uncompressed size limit of {limit} bytes while reading a non-seekable stream.")
                {
                    LimitType = DocumentTooLargeException.SizeLimitType.MaxUncompressedSize,
                    MaxLimit = limit,
                    ActualValue = total
                };
            }

            buffer.Write(chunk, 0, read);
        }

        buffer.Position = 0;
        return buffer;
    }

    /// <summary>
    /// Validates a seekable package against the entry-count, declared-size and compression-ratio limits.
    /// Limits set to 0 (or below) are skipped. Declared sizes come from the zip central directory.
    /// </summary>
    /// <param name="package">A seekable package stream. Its position is reset to 0 on return.</param>
    /// <param name="options">The limits to enforce. Must already be validated.</param>
    /// <exception cref="DocumentTooLargeException">A limit is exceeded. <see cref="DocumentTooLargeException.LimitType"/> names the limit.</exception>
    /// <exception cref="InvalidDataException">The stream is not a readable zip archive.</exception>
    internal static void Validate(Stream package, ReaderOptions options)
    {
        using (var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true))
        {
            ValidateEntries(zip, options);
        }

        package.Position = 0;
    }

    private static void ValidateEntries(ZipArchive zip, ReaderOptions options)
    {
        var entries = zip.Entries;
        if (options.MaxEntryCount > 0 && entries.Count > options.MaxEntryCount)
        {
            throw new DocumentTooLargeException(
                $"Document contains {entries.Count} entries, exceeding maximum entry count limit of {options.MaxEntryCount}.")
            {
                LimitType = DocumentTooLargeException.SizeLimitType.MaxEntryCount,
                MaxLimit = options.MaxEntryCount,
                ActualValue = entries.Count
            };
        }

        long totalUncompressed = 0;
        long totalCompressed = 0;

        foreach (var entry in entries)
        {
            totalUncompressed = SaturatingAdd(totalUncompressed, entry.Length);
            totalCompressed = SaturatingAdd(totalCompressed, entry.CompressedLength);

            // A zero-byte compressed size is treated as 1 so the ratio stays finite.
            if (options.MaxCompressionRatio > 0 && entry.Length > 0)
            {
                double entryRatio = (double)entry.Length / Math.Max(entry.CompressedLength, 1);
                if (entryRatio > options.MaxCompressionRatio)
                {
                    throw CompressionRatioException(entryRatio, options.MaxCompressionRatio, $"Entry '{entry.FullName}'");
                }
            }
        }

        if (options.MaxUncompressedSize > 0 && totalUncompressed > options.MaxUncompressedSize)
        {
            throw new DocumentTooLargeException(
                $"Document total decompressed size {totalUncompressed} bytes exceeds limit of {options.MaxUncompressedSize} bytes.")
            {
                LimitType = DocumentTooLargeException.SizeLimitType.MaxUncompressedSize,
                MaxLimit = options.MaxUncompressedSize,
                ActualValue = totalUncompressed
            };
        }

        if (options.MaxCompressionRatio > 0 && totalUncompressed > 0)
        {
            double ratio = (double)totalUncompressed / Math.Max(totalCompressed, 1);
            if (ratio > options.MaxCompressionRatio)
            {
                throw CompressionRatioException(ratio, options.MaxCompressionRatio, "Document");
            }
        }
    }

    private static DocumentTooLargeException CompressionRatioException(double ratio, int maxRatio, string subject)
    {
        return new DocumentTooLargeException(
            $"{subject} compression ratio {ratio:N2}:1 exceeds maximum allowed ratio of {maxRatio}:1.")
        {
            LimitType = DocumentTooLargeException.SizeLimitType.MaxCompressionRatio,
            MaxLimit = maxRatio,
            ActualValue = (long)ratio
        };
    }

    private static long SaturatingAdd(long total, long value) =>
        value > long.MaxValue - total ? long.MaxValue : total + value;
}
