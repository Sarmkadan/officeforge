using Xunit;
using OfficeForge.Models;

namespace OfficeForge.Cli.Tests;

public sealed class FillTemplateCommandTests : IDisposable
{
    private readonly TempDirectory _temp = new();

    public void Dispose() => _temp.Dispose();

    [Fact]
    public async Task FillTemplate_Docx_WritesFilledCopy()
    {
        // Arrange
        var template = _temp.File("template.docx");
        var output = _temp.File("filled.docx");
        CliTestHarness.SaveDocument(template, "Hello {{name}}");

        // Act
        var result = await CliTestHarness.RunAsync("fill-template", template, output, "--set", "name=Ada");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Contains("Hello Ada", OfficeDocument.OpenDocument(output).ToPlainText());
    }

    [Fact]
    public async Task FillTemplate_Xlsx_WritesFilledCopy()
    {
        // Arrange
        var template = _temp.File("template.xlsx");
        var output = _temp.File("filled.xlsx");
        CliTestHarness.SaveWorkbook(template, wb => wb.AddSheet("Sheet1")["A1"] = CellValue.FromText("Hello {{name}}"));

        // Act
        var result = await CliTestHarness.RunAsync("fill-template", template, output, "--set", "name=Ada");

        // Assert
        Assert.Equal(0, result.ExitCode);
        Assert.Equal("Hello Ada", OfficeDocument.OpenWorkbook(output).Sheets[0]["A1"].Text);
    }

    [Fact]
    public async Task FillTemplate_Pptx_ReturnsNonZeroExitAndWritesNothing()
    {
        // Arrange
        var template = _temp.File("deck.pptx");
        var output = _temp.File("filled.pptx");

        // Act
        var result = await CliTestHarness.RunAsync("fill-template", template, output, "--set", "name=Ada");

        // Assert
        Assert.NotEqual(0, result.ExitCode);
        Assert.Contains("Template filling supports .docx and .xlsx files.", result.StdErr);
        Assert.False(File.Exists(output));
    }
}
