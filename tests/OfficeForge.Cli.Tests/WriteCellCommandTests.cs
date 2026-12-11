using Xunit;
using OfficeForge.Models;

namespace OfficeForge.Cli.Tests;

public sealed class WriteCellCommandTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public async Task WriteCell_MissingFile_CreatesWorkbookWithDefaultSheet()
    {
        // Arrange
        var path = _temp.File("new.xlsx");

        // Act
        var result = await CliTestHarness.RunAsync("write-cell", path, "B2", "42");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.True(File.Exists(path));
        var workbook = OfficeDocument.OpenWorkbook(path);
        Assert.Single(workbook.Sheets);
        Assert.Equal("Sheet1", workbook.Sheets[0].Name);
        Assert.Equal(CellValue.FromNumber(42), workbook.Sheets[0]["B2"]);
    }

    [Fact]
    public async Task WriteCell_MissingFileWithSheetOption_CreatesNamedSheet()
    {
        // Arrange
        var path = _temp.File("new.xlsx");

        // Act
        var result = await CliTestHarness.RunAsync("write-cell", path, "A1", "hi", "--sheet", "Data");

        // Assert
        Assert.Equal(0, result.ExitCode);
        var workbook = OfficeDocument.OpenWorkbook(path);
        Assert.Single(workbook.Sheets);
        Assert.Equal("Data", workbook.Sheets[0].Name);
        Assert.Equal("hi", workbook.Sheets[0]["A1"].Text);
    }

    [Theory]
    [InlineData("=SUM(A1)", CellValueKind.Formula, "=SUM(A1)")]
    [InlineData("true", CellValueKind.Boolean, "TRUE")]
    [InlineData("FALSE", CellValueKind.Boolean, "FALSE")]
    [InlineData("1.5", CellValueKind.Number, "1.5")]
    [InlineData("1e3", CellValueKind.Number, "1000")]
    [InlineData("hello", CellValueKind.Text, "hello")]
    [InlineData("1,000", CellValueKind.Text, "1,000")]
    [InlineData("NaN", CellValueKind.Text, "NaN")]
    public async Task WriteCell_ValueArgument_StoresParsedKind(string input, CellValueKind expectedKind, string expectedDisplay)
    {
        // Arrange
        var path = _temp.File("values.xlsx");

        // Act
        var result = await CliTestHarness.RunAsync("write-cell", path, "A1", input);

        // Assert
        Assert.Equal(0, result.ExitCode);
        var cell = OfficeDocument.OpenWorkbook(path).Sheets[0]["A1"];
        Assert.Equal(expectedKind, cell.Kind);
        Assert.Equal(expectedDisplay, cell.ToString());
    }
}
