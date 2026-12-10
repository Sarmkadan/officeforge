using System.IO;
using System.IO.Compression;
using OfficeForge.Models;
using OfficeForge.Slides;
using OfficeForge.Spreadsheets;
using OfficeForge.Words;
using Xunit;

namespace OfficeForge.Tests;

public class ZipPackageGuardTests
{
    /// <summary>
    /// Reads the stream with the reader that matches <paramref name="format"/>.
    /// </summary>
    static void ReadAs(string format, Stream stream, ReaderOptions options)
    {
        switch (format)
        {
            case "xlsx": new XlsxReader().Read(stream, options); break;
            case "docx": new DocxReader().Read(stream, options); break;
            case "pptx": new PptxReader().Read(stream, options); break;
            default: throw new ArgumentOutOfRangeException(nameof(format), format, null);
        }
    }

    /// <summary>
    /// Builds a zip with 150 tiny entries followed by one 20 MB all-zero entry. The bomb entry compresses about 1000:1,
    /// and the default limits otherwise accept the archive.
    /// </summary>
    static MemoryStream CreateZipWithBombAfterManySmallEntries()
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (int i = 0; i < 150; i++)
            {
                using var entry = zip.CreateEntry($"tiny{i}.xml").Open();
                entry.Write("<x/>"u8);
            }

            using var bomb = zip.CreateEntry("xl/bomb.xml", CompressionLevel.SmallestSize).Open();
            bomb.Write(new byte[20_000_000]);
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Builds a zip with three 60 KB all-zero entries. The package is about 1 KB on disk, but the declared
    /// uncompressed sum is 180 KB.
    /// </summary>
    static MemoryStream CreateZipWithLargeDeclaredSum()
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (int i = 0; i < 3; i++)
            {
                using var entry = zip.CreateEntry($"part{i}.xml", CompressionLevel.SmallestSize).Open();
                entry.Write(new byte[60_000]);
            }
        }

        stream.Position = 0;
        return stream;
    }

    static MemoryStream CreateDocxWithParagraph(string text)
    {
        var model = new DocumentModel();
        model.AddParagraph(text);
        var stream = new MemoryStream();
        new DocxWriter().Write(model, stream);
        stream.Position = 0;
        return stream;
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_BombAfterManySmallEntries_ThrowsMaxCompressionRatio(string format)
    {
        // Arrange
        using var stream = CreateZipWithBombAfterManySmallEntries();
        var options = ReaderOptions.Default;

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxCompressionRatio, ex.LimitType);
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_DeclaredSizeSumOverLimit_ThrowsMaxUncompressedSize(string format)
    {
        // Arrange: the compressed package is far below the limit, but the declared entry sizes are not.
        using var stream = CreateZipWithLargeDeclaredSum();
        var options = new ReaderOptions
        {
            MaxUncompressedSize = 10_000,
            MaxEntryCount = 10_000,
            MaxCompressionRatio = 100_000,
            MaxPartSize = 10_000_000
        };

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxUncompressedSize, ex.LimitType);
        Assert.Equal(180_000, ex.ActualValue);
    }

    [Fact]
    public void Read_NonSeekableOversizedDocument_ThrowsMaxUncompressedSize()
    {
        // Arrange
        using var source = CreateDocxWithParagraph("This document is larger than the 100-byte test limit.");
        using var stream = new NonSeekableStream(source);
        var options = ReaderOptions.Default;
        options.MaxUncompressedSize = 100;

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => new DocxReader().Read(stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxUncompressedSize, ex.LimitType);
        Assert.Equal(100, ex.MaxLimit);
    }

    [Fact]
    public void Read_NonSeekableNormalDocument_ReturnsParagraphs()
    {
        // Arrange
        using var source = CreateDocxWithParagraph("Streamed without seeking.");
        using var stream = new NonSeekableStream(source);

        // Act
        var doc = new DocxReader().Read(stream);

        // Assert
        Assert.Equal("Streamed without seeking.", Assert.Single(doc.Paragraphs).Text);
    }

    /// <summary>
    /// Forward-only wrapper that hides seeking, so the reader must buffer the input.
    /// </summary>
    sealed class NonSeekableStream(Stream inner) : Stream
    {
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
