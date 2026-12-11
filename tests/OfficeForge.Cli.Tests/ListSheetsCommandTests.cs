using Xunit;
using OfficeForge.Models;

namespace OfficeForge.Cli.Tests;

public sealed class ListSheetsCommandTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public async Task ListSheets_SheetsWithCells_ReportsUsedRange()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb =>
        {
            var data = wb.AddSheet("Data");
            data["A1"] = CellValue.FromText("a");
            data["C3"] = CellValue.FromNumber(3);
        });

        // Act
        var result = await CliTestHarness.RunAsync("list-sheets", path);

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal("Data\tA1:C3" + Environment.NewLine, result.StdOut);
    }

    [Fact]
    public async Task ListSheets_SheetWithoutCells_ReportsEmpty()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb =>
        {
            wb.AddSheet("Data")["A1"] = CellValue.FromText("a");
            wb.AddSheet("Blank");
        });

        // Act
        var result = await CliTestHarness.RunAsync("list-sheets", path);

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal("Data\tA1:A1" + Environment.NewLine + "Blank\t(empty)" + Environment.NewLine, result.StdOut);
    }
}
