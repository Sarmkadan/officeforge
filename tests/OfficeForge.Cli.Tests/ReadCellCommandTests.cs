using Xunit;
using OfficeForge.Models;

namespace OfficeForge.Cli.Tests;

public sealed class ReadCellCommandTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public async Task ReadCell_NoSheetOption_ReadsFirstSheet()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb =>
        {
            wb.AddSheet("First")["A1"] = CellValue.FromText("alpha");
            wb.AddSheet("Second")["A1"] = CellValue.FromText("beta");
        });

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal("alpha" + Environment.NewLine, result.StdOut);
    }

    [Fact]
    public async Task ReadCell_SheetOption_ReadsNamedSheet()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb =>
        {
            wb.AddSheet("First")["A1"] = CellValue.FromText("alpha");
            wb.AddSheet("Second")["A1"] = CellValue.FromText("beta");
        });

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1", "--sheet", "Second");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal("beta" + Environment.NewLine, result.StdOut);
    }

    [Fact]
    public async Task ReadCell_UnknownSheet_ReturnsNonZeroExitWithMessage()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb => wb.AddSheet("First")["A1"] = CellValue.FromText("alpha"));

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1", "--sheet", "Nope");

        // Assert
        Assert.NotEqual(0, result.ExitCode);
        Assert.Contains("Sheet 'Nope' not found.", result.StdErr);
        Assert.DoesNotContain("alpha", result.StdOut);
    }

    [Fact]
    public async Task ReadCell_MissingFile_ReturnsNonZeroExitWithMessage()
    {
        // Arrange
        var path = _temp.File("missing.xlsx");

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1");

        // Assert
        Assert.NotEqual(0, result.ExitCode);
        Assert.Contains("missing.xlsx", result.StdErr);
        Assert.Equal(string.Empty, result.StdOut);
    }
}
