using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using OfficeForge.Spreadsheets;
using Xunit;

namespace OfficeForge.Tests;

public class ReaderOptionsTests
{
    /// <summary>
    /// Builds a minimal xlsx whose workbook part is larger than the default 10 MB part limit.
    /// The payload is random base64 text inside an XML comment, so it does not compress below the ratio limit.
    /// </summary>
    static MemoryStream CreateXlsxWithOversizedWorkbookPart()
    {
        var payload = Convert.ToBase64String(RandomNumberGenerator.GetBytes(7_600_000));
        var workbookXml = $"<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><!--{payload}--><sheets/></workbook>";

        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(zip, "[Content_Types].xml",
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "</Types>");
            WriteEntry(zip, "_rels/.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");
            WriteEntry(zip, "xl/workbook.xml", workbookXml);
        }

        stream.Position = 0;
        return stream;
    }

    static void WriteEntry(ZipArchive zip, string name, string content)
    {
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    [Fact]
    public void Default_WhenMaxPartSizeMutated_ReadStillRejectsOversizedPart()
    {
        // Arrange
        using var stream = CreateXlsxWithOversizedWorkbookPart();
        var original = ReaderOptions.Default.MaxPartSize;

        // Act: a caller tries to disable the part limit on the instance it received
        ReaderOptions.Default.MaxPartSize = 0;
        var fresh = ReaderOptions.Default;
        var ex = Assert.Throws<DocumentTooLargeException>(() => new XlsxReader().Read(stream));

        // Assert
        Assert.Equal(10_000_000, original);
        Assert.Equal(10_000_000, fresh.MaxPartSize);
        Assert.Equal(DocumentTooLargeException.SizeLimitType.MaxPartSize, ex.LimitType);
        Assert.Equal(10_000_000, ex.MaxLimit);
    }
}
