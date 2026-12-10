using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using OfficeForge.Models;
using OfficeForge.Spreadsheets;
using OfficeForge.Words;
using Xunit;

namespace OfficeForge.Tests;

public class AtomicWriteAsyncTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeforge-atomic-" + Guid.NewGuid().ToString("N"));

    public AtomicWriteAsyncTests()
    {
        Directory.CreateDirectory(_directory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_directory))
            Directory.Delete(_directory, recursive: true);
    }

    [Fact]
    public async Task XlsxWriteAsync_PreCancelledToken_LeavesExistingFileByteIdentical()
    {
        // Arrange
        var path = Path.Combine(_directory, "book.xlsx");
        var original = new byte[] { 1, 2, 3, 4, 5 };
        await File.WriteAllBytesAsync(path, original);
        var workbook = new WorkbookModel();
        workbook.AddSheet("Data")["A1"] = CellValue.FromText("new");
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        // Act
        var exception = await Record.ExceptionAsync(() => new XlsxWriter().WriteAsync(workbook, path, cts.Token));

        // Assert
        Assert.IsAssignableFrom<OperationCanceledException>(exception);
        Assert.Equal(original, await File.ReadAllBytesAsync(path));
        Assert.Equal(["book.xlsx"], Directory.GetFiles(_directory).Select(Path.GetFileName));
    }

    [Fact]
    public async Task DocxWriteAsync_PreCancelledToken_LeavesExistingFileByteIdentical()
    {
        // Arrange
        var path = Path.Combine(_directory, "doc.docx");
        var original = new byte[] { 9, 8, 7 };
        await File.WriteAllBytesAsync(path, original);
        var document = new DocumentModel();
        document.AddParagraph("new");
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        // Act
        var exception = await Record.ExceptionAsync(() => new DocxWriter().WriteAsync(document, path, cts.Token));

        // Assert
        Assert.IsAssignableFrom<OperationCanceledException>(exception);
        Assert.Equal(original, await File.ReadAllBytesAsync(path));
        Assert.Equal(["doc.docx"], Directory.GetFiles(_directory).Select(Path.GetFileName));
    }

    [Fact]
    public async Task XlsxWriteAsync_WriteThrows_LeavesExistingFileByteIdenticalAndNoTempFile()
    {
        // Arrange
        var path = Path.Combine(_directory, "book.xlsx");
        var original = new byte[] { 4, 4, 4, 4 };
        await File.WriteAllBytesAsync(path, original);
        var workbook = new WorkbookModel();
        // A control character in a formula is not valid XML, so the package serialisation fails mid-write.
        workbook.AddSheet("Data")["A1"] = CellValue.FromFormula("SUM(\u0001)");

        // Act
        var exception = await Record.ExceptionAsync(() => new XlsxWriter().WriteAsync(workbook, path));

        // Assert
        Assert.NotNull(exception);
        Assert.Equal(original, await File.ReadAllBytesAsync(path));
        Assert.Equal(["book.xlsx"], Directory.GetFiles(_directory).Select(Path.GetFileName));
    }

    [Fact]
    public async Task XlsxWriteAsync_Success_ReplacesExistingFile()
    {
        // Arrange
        var path = Path.Combine(_directory, "book.xlsx");
        await File.WriteAllBytesAsync(path, new byte[] { 0 });
        var workbook = new WorkbookModel();
        workbook.AddSheet("Data")["A1"] = CellValue.FromText("value");

        // Act
        await new XlsxWriter().WriteAsync(workbook, path);

        // Assert
        var loaded = OfficeDocument.OpenWorkbook(path);
        Assert.Equal("value", loaded.FindSheet("Data")!["A1"].Text);
        Assert.Equal(["book.xlsx"], Directory.GetFiles(_directory).Select(Path.GetFileName));
    }
}
