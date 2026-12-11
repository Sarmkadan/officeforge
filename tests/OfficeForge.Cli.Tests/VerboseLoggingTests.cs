using Xunit;
using System.Text.RegularExpressions;
using OfficeForge.Models;

namespace OfficeForge.Cli.Tests;

public sealed class VerboseLoggingTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public async Task Verbose_ReadCell_WritesStructuredEventToStderr()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb => wb.AddSheet("First")["A1"] = CellValue.FromText("alpha"));
        var expected = "^officeforge read-cell file=" + Regex.Escape(Path.GetFullPath(path))
            + " sheet=First cell=A1 elapsed_ms=\\d+\\r?\\n$";

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1", "--verbose");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Matches(expected, result.StdErr);
        Assert.Equal("alpha" + Environment.NewLine, result.StdOut);
    }

    [Fact]
    public async Task Verbose_ReadCellFailure_StillWritesEventToStderr()
    {
        // Arrange
        var path = _temp.File("missing.xlsx");

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1", "--verbose");

        // Assert
        Assert.NotEqual(0, result.ExitCode);
        Assert.StartsWith("officeforge read-cell ", result.StdErr);
    }

    [Fact]
    public async Task NoVerbose_ReadCell_WritesNothingToStderr()
    {
        // Arrange
        var path = _temp.File("book.xlsx");
        CliTestHarness.SaveWorkbook(path, wb => wb.AddSheet("First")["A1"] = CellValue.FromText("alpha"));

        // Act
        var result = await CliTestHarness.RunAsync("read-cell", path, "A1");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal(string.Empty, result.StdErr);
    }
}
