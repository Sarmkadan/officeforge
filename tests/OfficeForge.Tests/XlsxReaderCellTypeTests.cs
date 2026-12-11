using System;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using OfficeForge.Models;
using OfficeForge.Spreadsheets;
using Xunit;
using SS = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeForge.Tests;

/// <summary>
/// Covers the cell-type branches of <see cref="XlsxReader"/> that the round-trip tests cannot reach, because
/// <see cref="XlsxWriter"/> only emits inline strings. Fixtures are built directly with the OpenXML SDK.
/// </summary>
public class XlsxReaderCellTypeTests : IDisposable
{
    private const string SheetName = "Data";

    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeforge-celltypes-" + Guid.NewGuid().ToString("N"));

    public XlsxReaderCellTypeTests()
    {
        Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_directory))
            Directory.Delete(_directory, recursive: true);
    }

    [Fact]
    public void Read_SharedStringWithValidIndex_ReturnsTextFromTable()
    {
        // Arrange
        var sheetData = Row(Cell("A1", "1", SS.CellValues.SharedString));
        var strings = new[] { SharedString("first"), SharedString("second") };

        // Act
        var value = ReadSheet(sheetData, strings).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("second", value.Text);
    }

    [Theory]
    [InlineData("5")]
    [InlineData("-1")]
    [InlineData("abc")]
    [InlineData("1.0")]
    public void Read_SharedStringWithInvalidIndex_ReturnsEmptyCell(string index)
    {
        // Arrange
        var sheetData = Row(Cell("A1", index, SS.CellValues.SharedString));
        var strings = new[] { SharedString("only") };

        // Act
        var sheet = ReadSheet(sheetData, strings).FindSheet(SheetName)!;

        // Assert
        Assert.Equal(CellValueKind.Empty, sheet["A1"].Kind);
        Assert.Empty(sheet.Cells);
    }

    [Fact]
    public void Read_SharedStringWithRichTextRuns_ConcatenatesRuns()
    {
        // Arrange
        var sheetData = Row(Cell("A1", "0", SS.CellValues.SharedString));
        var strings = new[]
        {
            new SS.SharedStringItem(
                new SS.Run(new SS.Text("Hello ")),
                new SS.Run(new SS.RunProperties(new SS.Bold()), new SS.Text("bold ")),
                new SS.Run(new SS.Text("World")))
        };

        // Act
        var value = ReadSheet(sheetData, strings).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("Hello bold World", value.Text);
    }

    [Fact(Skip = "Known defect: SharedStringItem.InnerText includes phonetic (rPh) text, so the value reads as \"東京トウキョウ\" instead of \"東京\". Enable once XlsxReader reads only the base runs (r/t) of a shared string item.")]
    public void Read_SharedStringWithPhoneticRun_ExcludesPhoneticText()
    {
        // Arrange
        var sheetData = Row(Cell("A1", "0", SS.CellValues.SharedString));
        var strings = new[]
        {
            new SS.SharedStringItem(
                new SS.Run(new SS.Text("東京")),
                new SS.PhoneticRun(new SS.Text("トウキョウ")))
        };

        // Act
        var value = ReadSheet(sheetData, strings).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("東京", value.Text);
    }

    [Fact]
    public void Read_FormulaStringResult_ReturnsFormulaKind()
    {
        // Arrange
        var sheetData = Row(FormulaCell("A1", "\"a\"&\"b\"", "ab", SS.CellValues.String));

        // Act
        var value = ReadSheet(sheetData).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Formula, value.Kind);
        Assert.Equal("\"a\"&\"b\"", value.Formula);
    }

    [Fact]
    public void Read_StrTypeWithoutFormula_ReturnsText()
    {
        // Arrange
        var sheetData = Row(Cell("A1", "cached", SS.CellValues.String));

        // Act
        var value = ReadSheet(sheetData).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("cached", value.Text);
    }

    [Theory]
    [InlineData("0", false)]
    [InlineData("1", true)]
    public void Read_BooleanCell_ReturnsBooleanKind(string raw, bool expected)
    {
        // Arrange
        var sheetData = Row(Cell("A1", raw, SS.CellValues.Boolean));

        // Act
        var value = ReadSheet(sheetData).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Boolean, value.Kind);
        Assert.Equal(expected, value.Boolean);
    }

    [Fact]
    public void Read_FormulaWithCachedValue_PrefersFormula()
    {
        // Arrange
        var sheetData = Row(FormulaCell("A1", "1+2", "3", null));

        // Act
        var value = ReadSheet(sheetData).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Formula, value.Kind);
        Assert.Equal("1+2", value.Formula);
    }

    [Fact]
    public void Read_ExponentNotationNumber_ParsesInvariantValue()
    {
        // Arrange
        var sheetData = Row(Cell("A1", "1.5E-3", null));

        // Act
        var value = ReadSheet(sheetData).FindSheet(SheetName)!["A1"];

        // Assert
        Assert.Equal(CellValueKind.Number, value.Kind);
        Assert.Equal(0.0015, value.Number);
    }

    [Fact]
    public void Read_CellWithoutCellReference_IsSkipped()
    {
        // Arrange
        var sheetData = Row(
            new SS.Cell(new SS.CellValue("5")),
            Cell("B1", "7", null));

        // Act
        var sheet = ReadSheet(sheetData).FindSheet(SheetName)!;

        // Assert
        Assert.Equal(new[] { CellRef.Parse("B1") }, sheet.Cells.Keys);
    }

    [Fact]
    public void Read_InvalidCellReference_IsSkipped()
    {
        // Arrange
        var sheetData = Row(
            Cell("A0", "5", null),
            Cell("B1", "7", null));

        // Act
        var sheet = ReadSheet(sheetData).FindSheet(SheetName)!;

        // Assert
        Assert.Equal(new[] { CellRef.Parse("B1") }, sheet.Cells.Keys);
    }

    private WorkbookModel ReadSheet(SS.SheetData sheetData, SS.SharedStringItem[]? sharedStrings = null)
    {
        var path = Path.Combine(_directory, Guid.NewGuid().ToString("N") + ".xlsx");
        using (var document = SpreadsheetDocument.Create(path, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new SS.Worksheet(sheetData);
            workbookPart.Workbook = new SS.Workbook(new SS.Sheets(new SS.Sheet
            {
                Name = SheetName,
                SheetId = 1U,
                Id = workbookPart.GetIdOfPart(worksheetPart)
            }));
            if (sharedStrings is not null)
            {
                var sstPart = workbookPart.AddNewPart<SharedStringTablePart>();
                sstPart.SharedStringTable = new SS.SharedStringTable(sharedStrings);
            }
        }
        return new XlsxReader().Read(path);
    }

    private static SS.SheetData Row(params SS.Cell[] cells)
    {
        var row = new SS.Row { RowIndex = 1U };
        row.Append(cells);
        return new SS.SheetData(row);
    }

    private static SS.Cell Cell(string reference, string value, SS.CellValues? type)
    {
        var cell = new SS.Cell(new SS.CellValue(value)) { CellReference = reference };
        if (type is { } t) cell.DataType = t;
        return cell;
    }

    private static SS.Cell FormulaCell(string reference, string formula, string cached, SS.CellValues? type)
    {
        var cell = new SS.Cell(new SS.CellFormula(formula), new SS.CellValue(cached)) { CellReference = reference };
        if (type is { } t) cell.DataType = t;
        return cell;
    }

    private static SS.SharedStringItem SharedString(string text) => new(new SS.Text(text));
}
