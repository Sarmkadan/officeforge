using System;
using System.IO;
using OfficeForge.Models;
using OfficeForge.Spreadsheets;
using OfficeForge.Words;
using Xunit;

namespace OfficeForge.Tests;

// Changes the process working directory, so it must not run in parallel with other tests.
[Collection("CurrentDirectory")]
public sealed class PathGuardTests : IDisposable
{
    private readonly string _originalDirectory;
    private readonly string _workDirectory;

    public PathGuardTests()
    {
        _originalDirectory = Directory.GetCurrentDirectory();
        _workDirectory = Path.Combine(Path.GetTempPath(), "officeforge-pathguard-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_workDirectory);
        Directory.SetCurrentDirectory(_workDirectory);
    }

    public void Dispose()
    {
        Directory.SetCurrentDirectory(_originalDirectory);
        Directory.Delete(_workDirectory, recursive: true);
    }

    [Fact]
    public void WriteRead_DotRelativeXlsxPath_RoundTripsWorkbook()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("Data")["A1"] = CellValue.FromText("hello");

        // Act
        new XlsxWriter().Write(workbook, "./x.xlsx");
        var read = new XlsxReader().Read("./x.xlsx");

        // Assert
        Assert.True(File.Exists(Path.Combine(_workDirectory, "x.xlsx")));
        Assert.Equal("hello", read.Sheets[0]["A1"].Text);
    }

    [Fact]
    public void WriteRead_ParentSegmentDocxPath_RoundTripsDocument()
    {
        // Arrange
        Directory.CreateDirectory(Path.Combine(_workDirectory, "sub"));
        var document = new DocumentModel();
        document.AddParagraph("hello");

        // Act
        new DocxWriter().Write(document, "sub/../x.docx");
        var read = new DocxReader().Read("sub/../x.docx");

        // Assert
        Assert.True(File.Exists(Path.Combine(_workDirectory, "x.docx")));
        Assert.Equal("hello", read.Paragraphs[0].Text);
    }

    [Fact]
    public void Write_PathContainsNullCharacter_ThrowsArgumentExceptionWithPathParam()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("Data");

        // Act
        var ex = Assert.Throws<ArgumentException>(() => new XlsxWriter().Write(workbook, "bad\0name.xlsx"));

        // Assert
        Assert.Equal("path", ex.ParamName);
    }

    [Fact]
    public void Read_PathContainsNullCharacter_ThrowsArgumentExceptionWithPathParam()
    {
        // Arrange
        var reader = new DocxReader();

        // Act
        var ex = Assert.Throws<ArgumentException>(() => reader.Read("bad\0name.docx"));

        // Assert
        Assert.Equal("path", ex.ParamName);
    }
}
