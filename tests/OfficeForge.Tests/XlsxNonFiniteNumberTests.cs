using System;
using System.IO;
using System.IO.Compression;
using OfficeForge.Models;
using Xunit;

namespace OfficeForge.Tests;

public class XlsxNonFiniteNumberTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeforge-nonfinite-" + Guid.NewGuid().ToString("N"));

    public XlsxNonFiniteNumberTests()
    {
        Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_directory))
            Directory.Delete(_directory, recursive: true);
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void Write_NonFiniteNumber_WritesErrorCellInsteadOfNumericValue(double value)
    {
        // Arrange
        var workbook = new WorkbookModel();
        var sheet = workbook.AddSheet("Data");
        sheet["A1"] = CellValue.FromNumber(value);
        var path = Path.Combine(_directory, "nonfinite.xlsx");

        // Act
        OfficeDocument.SaveWorkbook(workbook, path);
        var sheetXml = ReadSheetXml(path);
        var loaded = Record.Exception(() => OfficeDocument.OpenWorkbook(path));

        // Assert
        Assert.Null(loaded);
        Assert.DoesNotContain("NaN", sheetXml, StringComparison.Ordinal);
        Assert.DoesNotContain("Infinity", sheetXml, StringComparison.Ordinal);
        Assert.Contains("t=\"e\"", sheetXml, StringComparison.Ordinal);
        Assert.Contains("#NUM!", sheetXml, StringComparison.Ordinal);
        var readBack = OfficeDocument.OpenWorkbook(path).FindSheet("Data")!["A1"];
        Assert.NotEqual(CellValueKind.Number, readBack.Kind);
    }

    private static string ReadSheetXml(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry("xl/worksheets/sheet1.xml")
            ?? throw new InvalidOperationException("Worksheet part is missing from the workbook.");
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }
}
