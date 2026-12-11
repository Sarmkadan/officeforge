using System;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using OfficeForge.Models;
using OfficeForge.Slides;
using OfficeForge.Spreadsheets;
using OfficeForge.Words;
using Xunit;

namespace OfficeForge.Tests;

public class ReaderLimitsTests
{
    /// <summary>
    /// Options with every limit relaxed, so a test can enable exactly one limit.
    /// </summary>
    static ReaderOptions Unlimited() => new()
    {
        MaxUncompressedSize = 0,
        MaxEntryCount = 0,
        MaxCompressionRatio = 1_000_000,
        MaxPartSize = 0
    };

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
    /// Builds a valid document in memory whose text is <paramref name="text"/>. For xlsx the text goes into cell A1.
    /// </summary>
    static MemoryStream CreateDocument(string format, string text)
    {
        var stream = new MemoryStream();
        switch (format)
        {
            case "xlsx":
            {
                var workbook = new WorkbookModel();
                workbook.AddSheet("Data")["A1"] = CellValue.FromText(text);
                new XlsxWriter().Write(workbook, stream);
                break;
            }
            case "docx":
            {
                var model = new DocumentModel();
                model.AddParagraph(text);
                new DocxWriter().Write(model, stream);
                break;
            }
            case "pptx":
            {
                var model = new PresentationModel();
                model.AddSlide("Title").Shapes.Add(new ShapeTextModel { Name = "Body" });
                model.Slides[0].Shapes[0].Lines.Add(text);
                new PptxWriter().Write(model, stream);
                break;
            }
            default: throw new ArgumentOutOfRangeException(nameof(format), format, null);
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Builds a valid document whose checked part (worksheet, document body or slide) is about 200 KB.
    /// The xlsx variant uses numeric cells, because text would move into the shared-string part, which is not checked.
    /// </summary>
    static MemoryStream CreateDocumentWithLargePart(string format)
    {
        if (format != "xlsx")
        {
            return CreateDocument(format, RandomBase64(150_000));
        }

        var stream = new MemoryStream();
        var workbook = new WorkbookModel();
        var sheet = workbook.AddSheet("Data");
        for (int row = 1; row <= 5_000; row++)
        {
            sheet[new CellRef(row, 1)] = CellValue.FromNumber(row * 1.5);
        }

        new XlsxWriter().Write(workbook, stream);
        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Builds a zip archive with <paramref name="entryCount"/> small entries and no OPC content.
    /// </summary>
    static MemoryStream CreateZip(int entryCount)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            for (int i = 0; i < entryCount; i++)
            {
                using var entry = zip.CreateEntry($"part{i}.xml").Open();
                entry.Write("<x/>"u8);
            }
        }

        stream.Position = 0;
        return stream;
    }

    /// <summary>
    /// Returns random base64 text. It is incompressible, so it stays under the compression-ratio limit.
    /// </summary>
    static string RandomBase64(int byteCount) =>
        Convert.ToBase64String(RandomNumberGenerator.GetBytes(byteCount));

    /// <summary>
    /// Sets one named <see cref="ReaderOptions"/> property. Used by the validation tests.
    /// </summary>
    static void Assign(ReaderOptions options, string property, long value)
    {
        switch (property)
        {
            case nameof(ReaderOptions.MaxUncompressedSize): options.MaxUncompressedSize = value; break;
            case nameof(ReaderOptions.MaxEntryCount): options.MaxEntryCount = checked((int)value); break;
            case nameof(ReaderOptions.MaxCompressionRatio): options.MaxCompressionRatio = checked((int)value); break;
            case nameof(ReaderOptions.MaxPartSize): options.MaxPartSize = value; break;
            default: throw new ArgumentOutOfRangeException(nameof(property), property, null);
        }
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_EntryCountOverLimit_ThrowsMaxEntryCountWithValues(string format)
    {
        // Arrange: a zip with three entries against a limit of two. The entry check runs before the package is parsed.
        using var stream = CreateZip(3);
        var options = Unlimited();
        options.MaxEntryCount = 2;

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxEntryCount, ex.LimitType);
        Assert.Equal(2, ex.MaxLimit);
        Assert.Equal(3, ex.ActualValue);
    }

    [Theory]
    [InlineData("xlsx", "Worksheet 'Data'")]
    [InlineData("docx", "Document")]
    [InlineData("pptx", "Slide ")]
    public void Read_PartOverMaxPartSize_ThrowsMaxPartSizeWithPartName(string format, string expectedPartNamePrefix)
    {
        // Arrange: the checked part is about 200 KB, the limit is 100 KB
        using var stream = CreateDocumentWithLargePart(format);
        var options = Unlimited();
        options.MaxPartSize = 100_000;

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxPartSize, ex.LimitType);
        Assert.Equal(100_000, ex.MaxLimit);
        Assert.True(ex.ActualValue > ex.MaxLimit);
        Assert.NotNull(ex.PartName);
        Assert.StartsWith(expectedPartNamePrefix, ex.PartName);
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_RepeatedCharacterRun_ThrowsMaxCompressionRatio(string format)
    {
        // Arrange: 200,000 identical characters deflate to well under 1 KB (about 500:1 for the largest entry)
        using var stream = CreateDocument(format, new string('a', 200_000));
        var options = Unlimited();
        options.MaxCompressionRatio = 100;

        // Act
        var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxCompressionRatio, ex.LimitType);
        Assert.Equal(100, ex.MaxLimit);
        Assert.True(ex.ActualValue > 100);
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_MaxEntryCountZero_DisablesEntryLimit(string format)
    {
        // Arrange: a valid document has more than one entry, so a limit of 1 rejects it
        var limited = Unlimited();
        limited.MaxEntryCount = 1;
        using (var stream = CreateDocument(format, "hello"))
        {
            // Act
            var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, limited));

            // Assert
            Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxEntryCount, ex.LimitType);
        }

        using (var stream = CreateDocument(format, "hello"))
        {
            // Act: the same document with the entry limit set to 0
            var ex = Record.Exception(() => ReadAs(format, stream, Unlimited()));

            // Assert
            Assert.Null(ex);
        }
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_MaxPartSizeZero_DisablesPartLimit(string format)
    {
        // Arrange: the checked part is about 200 KB, so a limit of 100 KB rejects it
        var limited = Unlimited();
        limited.MaxPartSize = 100_000;
        using (var stream = CreateDocumentWithLargePart(format))
        {
            // Act
            var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, limited));

            // Assert
            Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxPartSize, ex.LimitType);
        }

        using (var stream = CreateDocumentWithLargePart(format))
        {
            // Act: the same document with the part limit set to 0
            var ex = Record.Exception(() => ReadAs(format, stream, Unlimited()));

            // Assert
            Assert.Null(ex);
        }
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_MaxUncompressedSizeZero_DisablesTotalSizeLimit(string format)
    {
        // Arrange: the document holds about 200 KB of declared content, so a 10 KB limit rejects it
        var limited = Unlimited();
        limited.MaxUncompressedSize = 10_000;
        using (var stream = CreateDocument(format, RandomBase64(150_000)))
        {
            // Act
            var ex = Assert.Throws<DocumentTooLargeException>(() => ReadAs(format, stream, limited));

            // Assert
            Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxUncompressedSize, ex.LimitType);
        }

        using (var stream = CreateDocument(format, RandomBase64(150_000)))
        {
            // Act: the same document with the total-size limit set to 0
            var ex = Record.Exception(() => ReadAs(format, stream, Unlimited()));

            // Assert
            Assert.Null(ex);
        }
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_MaxCompressionRatioZero_RejectedByValidate(string format)
    {
        // Arrange: the XML docs say 0 means "no limit", but Validate() rejects it. This test pins the current behaviour.
        using var stream = CreateDocument(format, "hello");
        var options = Unlimited();
        options.MaxCompressionRatio = 0;

        // Act
        var ex = Assert.Throws<ArgumentException>(() => ReadAs(format, stream, options));

        // Assert
        Assert.Equal(nameof(ReaderOptions.MaxCompressionRatio), ex.ParamName);
    }

    [Theory]
    [InlineData(nameof(ReaderOptions.MaxUncompressedSize), -1L)]
    [InlineData(nameof(ReaderOptions.MaxEntryCount), -1L)]
    [InlineData(nameof(ReaderOptions.MaxCompressionRatio), 0L)]
    [InlineData(nameof(ReaderOptions.MaxCompressionRatio), -1L)]
    [InlineData(nameof(ReaderOptions.MaxPartSize), -1L)]
    public void Validate_InvalidLimit_ThrowsArgumentExceptionForProperty(string property, long value)
    {
        // Arrange
        var options = Unlimited();
        Assign(options, property, value);

        // Act
        var ex = Assert.Throws<ArgumentException>(() => options.Validate());

        // Assert
        Assert.Equal(property, ex.ParamName);
    }

    [Theory]
    [InlineData(nameof(ReaderOptions.MaxUncompressedSize), 0L)]
    [InlineData(nameof(ReaderOptions.MaxEntryCount), 0L)]
    [InlineData(nameof(ReaderOptions.MaxCompressionRatio), 1L)]
    [InlineData(nameof(ReaderOptions.MaxPartSize), 0L)]
    public void Validate_ZeroOrPositiveLimit_DoesNotThrow(string property, long value)
    {
        // Arrange
        var options = Unlimited();
        Assign(options, property, value);

        // Act
        var ex = Record.Exception(() => options.Validate());

        // Assert
        Assert.Null(ex);
    }

    [Fact]
    public void Validate_DefaultAndPermissive_DoNotThrow()
    {
        // Arrange
        var defaults = ReaderOptions.Default;
        var permissive = ReaderOptions.Permissive;

        // Act
        var defaultsEx = Record.Exception(() => defaults.Validate());
        var permissiveEx = Record.Exception(() => permissive.Validate());

        // Assert
        Assert.Null(defaultsEx);
        Assert.Null(permissiveEx);
    }

    [Theory]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_NonZipBytes_CurrentlyThrowsInvalidDataException(string format)
    {
        // Arrange: ZipPackageGuard.Validate lets ZipArchive's InvalidDataException escape unwrapped
        using var stream = new MemoryStream("this is not a zip archive"u8.ToArray());

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => ReadAs(format, stream, ReaderOptions.Default));

        // Assert
        Assert.IsNotType<OfficeForgeFormatException>(ex);
    }

    [Theory(Skip = "ZipPackageGuard.Validate does not wrap ZipArchive's InvalidDataException in OfficeForgeFormatException. Wrap it there to enable.")]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_NonZipBytes_ThrowsOfficeForgeFormatException(string format)
    {
        // Arrange
        using var stream = new MemoryStream("this is not a zip archive"u8.ToArray());

        // Act
        var ex = Assert.Throws<OfficeForgeFormatException>(() => ReadAs(format, stream, ReaderOptions.Default));

        // Assert
        Assert.IsNotType<InvalidDataException>(ex);
    }

    [Theory]
    [InlineData("xlsx", "Workbook part missing.")]
    [InlineData("docx", "Document body missing.")]
    [InlineData("pptx", "Presentation part missing.")]
    public void Read_ZipWithoutOpcPackage_CurrentlyThrowsInvalidDataException(string format, string expectedMessage)
    {
        // Arrange: a valid zip with no [Content_Types].xml or package relationships. The SDK opens it without error,
        // so the reader's own "part missing" check fires.
        using var stream = CreateZip(2);

        // Act
        var ex = Assert.Throws<InvalidDataException>(() => ReadAs(format, stream, ReaderOptions.Default));

        // Assert
        Assert.Equal(expectedMessage, ex.Message);
    }

    [Theory(Skip = "A zip that is not an OPC package currently surfaces InvalidDataException from the reader, not OfficeForgeFormatException. Map it in the readers to enable.")]
    [InlineData("xlsx")]
    [InlineData("docx")]
    [InlineData("pptx")]
    public void Read_ZipWithoutOpcPackage_ThrowsOfficeForgeFormatException(string format)
    {
        // Arrange
        using var stream = CreateZip(2);

        // Act
        var ex = Assert.Throws<OfficeForgeFormatException>(() => ReadAs(format, stream, ReaderOptions.Default));

        // Assert
        Assert.NotNull(ex.InnerException);
    }
}
