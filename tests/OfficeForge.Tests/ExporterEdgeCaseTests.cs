using System;
using System.IO;
using System.Linq;
using OfficeForge;
using OfficeForge.Export;
using OfficeForge.Models;
using OfficeForge.Spreadsheets;
using OfficeForge.Words;
using OfficeForge.Slides;
using Xunit;

namespace OfficeForge.Tests;

/// <summary>
/// Edge-case tests for <see cref="WorkbookExporter"/>, <see cref="DocumentExporter"/> and <see cref="PresentationExporter"/>.
/// Covers empty/minimal models, null stream handling, and round-trip export/read scenarios.
/// </summary>
public class ExporterEdgeCaseTests : IDisposable
{
    private readonly string _dir = Directory.CreateTempSubdirectory("officeforge-exporter-tests").FullName;

    public void Dispose() => Directory.Delete(_dir, recursive: true);

    private string TempPath(string name) => Path.Combine(_dir, name);

    #region WorkbookExporter Tests

    [Fact]
    public void WorkbookExporter_ToMarkdown_EmptyWorkbook_ReturnsEmptyString()
    {
        // Arrange
        var workbook = new WorkbookModel();

        // Act
        var result = WorkbookExporter.ToMarkdown(workbook);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void WorkbookExporter_ToJson_EmptyWorkbook_ReturnsEmptyObject()
    {
        // Arrange
        var workbook = new WorkbookModel();

        // Act
        var result = WorkbookExporter.ToJson(workbook);

        // Assert
        Assert.Equal("{}", result.Trim());
    }

    [Fact]
    public void WorkbookExporter_ToPlainText_EmptyWorkbook_ReturnsEmptyString()
    {
        // Arrange
        var workbook = new WorkbookModel();

        // Act
        var result = WorkbookExporter.ToPlainText(workbook);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void WorkbookExporter_ToMarkdown_WorkbookWithEmptySheet_ReturnsSheetHeaderOnly()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("EmptySheet");

        // Act
        var result = WorkbookExporter.ToMarkdown(workbook);

        // Assert
        Assert.Contains("## EmptySheet", result);
        Assert.DoesNotContain("|", result); // No table since no cells
    }

    [Fact]
    public void WorkbookExporter_ToJson_WorkbookWithEmptySheet_ReturnsEmptySheetObject()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("EmptySheet");

        // Act
        var result = WorkbookExporter.ToJson(workbook);

        // Assert
        Assert.Contains("\"EmptySheet\": {}", result);
    }

    [Fact]
    public void WorkbookExporter_ToPlainText_WorkbookWithEmptySheet_ReturnsSheetNameOnly()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("EmptySheet");

        // Act
        var result = WorkbookExporter.ToPlainText(workbook);

        // Assert
        Assert.Equal("EmptySheet", result.Trim());
    }

    [Fact]
    public void WorkbookExporter_Export_NullWorkbook_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => WorkbookExporter.Export((WorkbookModel)null!, ExportFormat.Markdown));
        Assert.Equal("workbook", ex.ParamName);
    }

    [Fact]
    public void WorkbookExporter_Export_NullStream_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => WorkbookExporter.Export((Stream)null!, ExportFormat.Markdown));
        Assert.Equal("stream", ex.ParamName);
    }

    [Fact]
    public void WorkbookExporter_Export_NullPath_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => WorkbookExporter.Export((string)null!, ExportFormat.Markdown));
        Assert.Equal("path", ex.ParamName);
    }

    [Fact]
    public void WorkbookExporter_RoundTrip_EmptyWorkbook_PreservesEmptyState()
    {
        // Arrange
        var workbook = new WorkbookModel();
        var path = TempPath("empty-roundtrip.xlsx");

        // Act: Write empty workbook
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenWorkbook(path);

        // Assert: OpenXML SDK creates a default sheet "Sheet1" for empty workbooks
        Assert.Single(loaded.Sheets);
        Assert.Equal("Sheet1", loaded.Sheets[0].Name);
        Assert.Empty(loaded.Sheets[0].Cells);
    }

    [Fact]
    public void WorkbookExporter_RoundTrip_WorkbookWithEmptySheet_PreservesSheetName()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("MyEmptySheet");
        var path = TempPath("empty-sheet-roundtrip.xlsx");

        // Act: Write workbook with empty sheet
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenWorkbook(path);

        // Assert
        Assert.Single(loaded.Sheets);
        Assert.Equal("MyEmptySheet", loaded.Sheets[0].Name);
        Assert.Empty(loaded.Sheets[0].Cells);
    }

    [Fact]
    public void WorkbookExporter_RoundTrip_WorkbookWithData_PreservesAllCells()
    {
        // Arrange
        var workbook = new WorkbookModel();
        var sheet = workbook.AddSheet("Data");
        sheet["A1"] = CellValue.FromText("Name");
        sheet["B1"] = CellValue.FromText("Value");
        sheet["A2"] = CellValue.FromText("Test");
        sheet["B2"] = CellValue.FromNumber(42);
        sheet["A3"] = CellValue.FromBoolean(true);
        sheet["B3"] = CellValue.FromDateTime(new DateTime(2026, 1, 15));
        var path = TempPath("data-roundtrip.xlsx");

        // Act: Write workbook
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenWorkbook(path);

        // Assert
        Assert.Single(loaded.Sheets);
        Assert.Equal("Data", loaded.Sheets[0].Name);
        Assert.Equal("Name", loaded.Sheets[0]["A1"].Text);
        Assert.Equal("Value", loaded.Sheets[0]["B1"].Text);
        Assert.Equal("Test", loaded.Sheets[0]["A2"].Text);
        Assert.Equal(42, loaded.Sheets[0]["B2"].Number);
        Assert.True(loaded.Sheets[0]["A3"].Boolean);
        Assert.Equal(new DateTime(2026, 1, 15), loaded.Sheets[0]["B3"].DateTime);
    }

    [Fact]
    public void WorkbookExporter_RoundTrip_MultipleSheets_PreservesAllSheets()
    {
        // Arrange
        var workbook = new WorkbookModel();
        workbook.AddSheet("First")["A1"] = CellValue.FromNumber(1);
        workbook.AddSheet("Second")["B2"] = CellValue.FromNumber(2);
        workbook.AddSheet("Third")["C3"] = CellValue.FromNumber(3);
        var path = TempPath("multi-sheet-roundtrip.xlsx");

        // Act: Write workbook
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenWorkbook(path);

        // Assert
        Assert.Equal(3, loaded.Sheets.Count);
        Assert.Equal("First", loaded.Sheets[0].Name);
        Assert.Equal("Second", loaded.Sheets[1].Name);
        Assert.Equal("Third", loaded.Sheets[2].Name);
        Assert.Equal(1, loaded.Sheets[0]["A1"].Number);
        Assert.Equal(2, loaded.Sheets[1]["B2"].Number);
        Assert.Equal(3, loaded.Sheets[2]["C3"].Number);
    }

    [Fact]
    public void WorkbookExporter_Export_Stream_ReadsAndExportsCorrectly()
    {
        // Arrange
        var workbook = new WorkbookModel();
        var sheet = workbook.AddSheet("Test");
        sheet["A1"] = CellValue.FromText("Hello");
        sheet["B1"] = CellValue.FromNumber(123);
        var path = TempPath("stream-test.xlsx");
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Export from stream
        using var stream = File.OpenRead(path);
        var result = WorkbookExporter.Export(stream, ExportFormat.Markdown);

        // Assert
        Assert.Contains("## Test", result);
        Assert.Contains("| Hello | 123 |", result);
    }

    #endregion

    #region DocumentExporter Tests

    [Fact]
    public void DocumentExporter_ToMarkdown_EmptyDocument_ReturnsEmptyString()
    {
        // Arrange
        var doc = new DocumentModel();
        var exporter = new DocumentExporter();

        // Act
        var result = exporter.ToMarkdown(doc);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void DocumentExporter_ToJson_EmptyDocument_ReturnsEmptyArray()
    {
        // Arrange
        var doc = new DocumentModel();
        var exporter = new DocumentExporter();

        // Act
        var result = exporter.ToJson(doc);

        // Assert
        Assert.Equal("[]", result.Trim());
    }

    [Fact]
    public void DocumentExporter_Export_EmptyDocument_ReturnsEmptyString()
    {
        // Arrange
        var doc = new DocumentModel();
        var exporter = new DocumentExporter();

        // Act
        var result = exporter.Export(doc, ExportFormat.Text);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void DocumentExporter_ToMarkdown_DocumentWithEmptyParagraph_RendersEmptyLine()
    {
        // Arrange
        var doc = new DocumentModel();
        var paragraph = new ParagraphModel(); // No runs
        doc.Paragraphs.Add(paragraph);
        var exporter = new DocumentExporter();

        // Act
        var result = exporter.ToMarkdown(doc);

        // Assert: Empty paragraph produces an empty line
        Assert.Equal(Environment.NewLine + Environment.NewLine, result);
    }

    [Fact]
    public void DocumentExporter_ToJson_DocumentWithEmptyParagraph_IncludesEmptyParagraph()
    {
        // Arrange
        var doc = new DocumentModel();
        var paragraph = new ParagraphModel(); // No runs
        doc.Paragraphs.Add(paragraph);
        var exporter = new DocumentExporter();

        // Act
        var result = exporter.ToJson(doc);

        // Assert
        Assert.Contains("\"text\": \"\"", result);
        Assert.Contains("\"kind\": \"Body\"", result);
    }

    [Fact]
    public void DocumentExporter_Export_NullDocument_ThrowsArgumentNullException()
    {
        // Arrange
        var exporter = new DocumentExporter();

        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => exporter.Export((DocumentModel)null!, ExportFormat.Markdown));
        Assert.Equal("model", ex.ParamName);
    }

    [Fact]
    public void DocumentExporter_Export_NullStream_ThrowsArgumentNullException()
    {
        // Arrange
        var exporter = new DocumentExporter();

        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => exporter.Export((Stream)null!, ExportFormat.Markdown));
        Assert.Equal("stream", ex.ParamName);
    }

    [Fact]
    public void DocumentExporter_Export_NullPath_ThrowsArgumentNullException()
    {
        // Arrange
        var exporter = new DocumentExporter();

        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => exporter.Export((string)null!, ExportFormat.Markdown));
        Assert.Equal("path", ex.ParamName);
    }

    [Fact]
    public void DocumentExporter_RoundTrip_EmptyDocument_PreservesEmptyState()
    {
        // Arrange
        var doc = new DocumentModel();
        var path = TempPath("empty-doc-roundtrip.docx");

        // Act: Write empty document
        OfficeDocument.SaveDocument(doc, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenDocument(path);

        // Assert: Empty document has no paragraphs
        Assert.Empty(loaded.Paragraphs);
    }

    [Fact]
    public void DocumentExporter_RoundTrip_DocumentWithEmptyParagraph_PreservesEmptyParagraph()
    {
        // Arrange
        var doc = new DocumentModel();
        doc.Paragraphs.Add(new ParagraphModel()); // Empty paragraph
        var path = TempPath("empty-para-roundtrip.docx");

        // Act: Write document
        OfficeDocument.SaveDocument(doc, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenDocument(path);

        // Assert: Empty paragraph is preserved
        Assert.Single(loaded.Paragraphs);
        Assert.Empty(loaded.Paragraphs[0].Runs);
        Assert.Equal(string.Empty, loaded.Paragraphs[0].Text);
    }

    [Fact]
    public void DocumentExporter_RoundTrip_DocumentWithContent_PreservesAllParagraphs()
    {
        // Arrange
        var doc = new DocumentModel();
        var heading = doc.AddParagraph("Title");
        heading.Kind = ParagraphKind.Heading;
        heading.HeadingLevel = 1;
        doc.AddParagraph("Body text");
        var boldPara = doc.AddParagraph("Bold text", new RunStyle(Bold: true));
        var path = TempPath("content-roundtrip.docx");

        // Act: Write document
        OfficeDocument.SaveDocument(doc, path);

        // Act: Read back
        var loaded = OfficeDocument.OpenDocument(path);

        // Assert
        Assert.Equal(3, loaded.Paragraphs.Count);
        Assert.Equal(ParagraphKind.Heading, loaded.Paragraphs[0].Kind);
        Assert.Equal(1, loaded.Paragraphs[0].HeadingLevel);
        Assert.Equal("Title", loaded.Paragraphs[0].Text);
        Assert.Equal("Body text", loaded.Paragraphs[1].Text);
        Assert.Single(loaded.Paragraphs[2].Runs);
        Assert.True(loaded.Paragraphs[2].Runs[0].Style.Bold);
        Assert.Equal("Bold text", loaded.Paragraphs[2].Text);
    }

    [Fact]
    public void DocumentExporter_Export_Stream_ReadsAndExportsCorrectly()
    {
        // Arrange
        var doc = new DocumentModel();
        doc.AddParagraph("Test content");
        var path = TempPath("stream-test.docx");
        OfficeDocument.SaveDocument(doc, path);

        // Act: Export from stream
        using var stream = File.OpenRead(path);
        var result = new DocumentExporter().Export(stream, ExportFormat.Markdown);

        // Assert
        Assert.Contains("Test content", result);
    }

    #endregion

    #region PresentationExporter Tests

    [Fact]
    public void PresentationExporter_ToMarkdown_EmptyPresentation_ReturnsEmptyString()
    {
        // Arrange
        var presentation = new PresentationModel();

        // Act
        var result = PresentationExporter.ToMarkdown(presentation);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void PresentationExporter_ToJson_EmptyPresentation_ReturnsEmptyArray()
    {
        // Arrange
        var presentation = new PresentationModel();

        // Act
        var result = PresentationExporter.ToJson(presentation);

        // Assert
        Assert.Equal("[]", result.Trim());
    }

    [Fact]
    public void PresentationExporter_ToPlainText_EmptyPresentation_ReturnsEmptyString()
    {
        // Arrange
        var presentation = new PresentationModel();

        // Act
        var result = PresentationExporter.ToPlainText(presentation);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void PresentationExporter_Export_EmptyPresentation_ReturnsEmptyString()
    {
        // Arrange
        var presentation = new PresentationModel();

        // Act
        var result = PresentationExporter.Export(presentation, ExportFormat.Markdown);

        // Assert
        Assert.Equal(string.Empty, result);
    }

    [Fact]
    public void PresentationExporter_ToMarkdown_PresentationWithEmptySlide_RendersSlideTitleOnly()
    {
        // Arrange
        var presentation = new PresentationModel();
        presentation.AddSlide("Empty Slide");

        // Act
        var result = PresentationExporter.ToMarkdown(presentation);

        // Assert
        Assert.Contains("## Empty Slide", result);
        Assert.DoesNotContain("- ", result); // No bullet points since no shapes
    }

    [Fact]
    public void PresentationExporter_ToJson_PresentationWithEmptySlide_IncludesSlideWithEmptyShapes()
    {
        // Arrange
        var presentation = new PresentationModel();
        presentation.AddSlide("Empty Slide");

        // Act
        var result = PresentationExporter.ToJson(presentation);

        // Assert
        Assert.Contains("\"title\": \"Empty Slide\"", result);
        Assert.Contains("\"shapes\": []", result);
    }

    [Fact]
    public void PresentationExporter_ToPlainText_PresentationWithEmptySlide_ReturnsTitleOnly()
    {
        // Arrange
        var presentation = new PresentationModel();
        presentation.AddSlide("Empty Slide");

        // Act
        var result = PresentationExporter.ToPlainText(presentation);

        // Assert
        Assert.Equal("Empty Slide", result.Trim());
    }

    [Fact]
    public void PresentationExporter_Export_NullPresentation_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => PresentationExporter.Export((PresentationModel)null!, ExportFormat.Markdown));
        Assert.Equal("presentation", ex.ParamName);
    }

    [Fact]
    public void PresentationExporter_Export_NullStream_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => PresentationExporter.Export((Stream)null!, ExportFormat.Markdown));
        Assert.Equal("stream", ex.ParamName);
    }

    [Fact]
    public void PresentationExporter_Export_NullPath_ThrowsArgumentNullException()
    {
        // Act & Assert
        var ex = Assert.Throws<ArgumentNullException>(() => PresentationExporter.Export((string)null!, ExportFormat.Markdown));
        Assert.Equal("path", ex.ParamName);
    }

    [Fact]
    public void PresentationExporter_RoundTrip_EmptyPresentation_PreservesEmptyState()
    {
        // Arrange
        var presentation = new PresentationModel();
        var path = TempPath("empty-pptx-roundtrip.pptx");

        // Act: Write empty presentation
        var writer = new PptxWriter();
        writer.Write(presentation, path);

        // Act: Read back
        var reader = new PptxReader();
        var loaded = reader.Read(path);

        // Assert: Empty presentation has no slides
        Assert.Empty(loaded.Slides);
    }

    [Fact]
    public void PresentationExporter_RoundTrip_PresentationWithEmptySlide_PreservesSlide()
    {
        // Arrange
        var presentation = new PresentationModel();
        presentation.AddSlide("Empty Slide");
        var path = TempPath("empty-slide-roundtrip.pptx");

        // Act: Write presentation
        var writer = new PptxWriter();
        writer.Write(presentation, path);

        // Act: Read back
        var reader = new PptxReader();
        var loaded = reader.Read(path);

        // Assert
        Assert.Single(loaded.Slides);
        Assert.Equal("Empty Slide", loaded.Slides[0].Title);
        Assert.Empty(loaded.Slides[0].Shapes);
    }

    [Fact]
    public void PresentationExporter_RoundTrip_PresentationWithContent_PreservesAllSlides()
    {
        // Arrange
        var presentation = new PresentationModel
        {
            Title = "Test Presentation",
            Slides =
            {
                new SlideModel { Title = "Title Slide" },
                new SlideModel
                {
                    Title = "Agenda",
                    Shapes =
                    {
                        new ShapeTextModel
                        {
                            Name = "Content",
                            Lines = { "Item 1", "Item 2", "Item 3" }
                        }
                    }
                },
                new SlideModel
                {
                    Title = "Data",
                    Shapes =
                    {
                        new ShapeTextModel
                        {
                            Name = "Table",
                            Lines = { "Row 1: 10, 20", "Row 2: 30, 40" }
                        }
                    }
                }
            }
        };
        var path = TempPath("content-roundtrip.pptx");

        // Act: Write presentation
        var writer = new PptxWriter();
        writer.Write(presentation, path);

        // Act: Read back
        var reader = new PptxReader();
        var loaded = reader.Read(path);

        // Assert
        Assert.Equal(3, loaded.Slides.Count);
        Assert.Equal("Title Slide", loaded.Slides[0].Title);
        Assert.Equal("Agenda", loaded.Slides[1].Title);
        Assert.Single(loaded.Slides[1].Shapes);
        Assert.Contains("Item 1", loaded.Slides[1].Shapes[0].Lines);
        Assert.Contains("Item 2", loaded.Slides[1].Shapes[0].Lines);
        Assert.Contains("Item 3", loaded.Slides[1].Shapes[0].Lines);
        Assert.Equal("Data", loaded.Slides[2].Title);
        Assert.Single(loaded.Slides[2].Shapes);
        Assert.Contains("Row 1: 10, 20", loaded.Slides[2].Shapes[0].Lines);
        Assert.Contains("Row 2: 30, 40", loaded.Slides[2].Shapes[0].Lines);
    }

    [Fact]
    public void PresentationExporter_Export_Stream_ReadsAndExportsCorrectly()
    {
        // Arrange
        var presentation = new PresentationModel();
        presentation.AddSlide("Test Slide");
        var path = TempPath("stream-test.pptx");
        var writer = new PptxWriter();
        writer.Write(presentation, path);

        // Act: Export from stream
        using var stream = File.OpenRead(path);
        var result = PresentationExporter.Export(stream, ExportFormat.Markdown);

        // Assert
        Assert.Contains("## Test Slide", result);
    }

    #endregion

    #region Cross-Format Round-Trip Tests

    [Fact]
    public void RoundTrip_Workbook_ExportThenRead_PreservesData()
    {
        // Arrange
        var workbook = new WorkbookModel();
        var sheet = workbook.AddSheet("ExportTest");
        sheet["A1"] = CellValue.FromText("Key");
        sheet["B1"] = CellValue.FromText("Value");
        sheet["A2"] = CellValue.FromText("Test");
        sheet["B2"] = CellValue.FromNumber(999);
        var path = TempPath("export-read-roundtrip.xlsx");

        // Act: Write workbook
        OfficeDocument.SaveWorkbook(workbook, path);

        // Act: Export to markdown
        var markdown = OfficeDocument.Export(path, ExportFormat.Markdown);

        // Act: Read back
        var loaded = OfficeDocument.OpenWorkbook(path);

        // Assert: Data preserved
        Assert.Single(loaded.Sheets);
        Assert.Equal("ExportTest", loaded.Sheets[0].Name);
        Assert.Equal("Key", loaded.Sheets[0]["A1"].Text);
        Assert.Equal("Value", loaded.Sheets[0]["B1"].Text);
        Assert.Equal("Test", loaded.Sheets[0]["A2"].Text);
        Assert.Equal(999, loaded.Sheets[0]["B2"].Number);

        // Assert: Markdown export contains expected content
        Assert.Contains("## ExportTest", markdown);
        Assert.Contains("| Key | Value |", markdown);
        Assert.Contains("| Test | 999 |", markdown);
    }

    [Fact]
    public void RoundTrip_Document_ExportThenRead_PreservesData()
    {
        // Arrange
        var doc = new DocumentModel();
        var heading = doc.AddParagraph("Report");
        heading.Kind = ParagraphKind.Heading;
        heading.HeadingLevel = 1;
        doc.AddParagraph("Introduction text");
        var boldPara = doc.AddParagraph("Important note", new RunStyle(Bold: true));
        var path = TempPath("export-read-roundtrip.docx");

        // Act: Write document
        OfficeDocument.SaveDocument(doc, path);

        // Act: Export to markdown
        var markdown = OfficeDocument.Export(path, ExportFormat.Markdown);

        // Act: Read back
        var loaded = OfficeDocument.OpenDocument(path);

        // Assert: Data preserved
        Assert.Equal(3, loaded.Paragraphs.Count);
        Assert.Equal(ParagraphKind.Heading, loaded.Paragraphs[0].Kind);
        Assert.Equal(1, loaded.Paragraphs[0].HeadingLevel);
        Assert.Equal("Report", loaded.Paragraphs[0].Text);
        Assert.Equal("Introduction text", loaded.Paragraphs[1].Text);
        Assert.Single(loaded.Paragraphs[2].Runs);
        Assert.True(loaded.Paragraphs[2].Runs[0].Style.Bold);
        Assert.Equal("Important note", loaded.Paragraphs[2].Text);

        // Assert: Markdown export contains expected content
        Assert.Contains("# Report", markdown);
        Assert.Contains("Introduction text", markdown);
        Assert.Contains("**Important note**", markdown);
    }

    [Fact]
    public void RoundTrip_Presentation_ExportThenRead_PreservesData()
    {
        // Arrange
        var presentation = new PresentationModel
        {
            Title = "Export Test",
            Slides =
            {
                new SlideModel { Title = "Slide 1" },
                new SlideModel
                {
                    Title = "Slide 2",
                    Shapes =
                    {
                        new ShapeTextModel
                        {
                            Name = "Content",
                            Lines = { "Line 1", "Line 2" }
                        }
                    }
                }
            }
        };
        var path = TempPath("export-read-roundtrip.pptx");

        // Act: Write presentation
        var writer = new PptxWriter();
        writer.Write(presentation, path);

        // Act: Export to markdown
        var markdown = OfficeDocument.Export(path, ExportFormat.Markdown);

        // Act: Read back
        var reader = new PptxReader();
        var loaded = reader.Read(path);

        // Assert: Data preserved
        Assert.Equal(2, loaded.Slides.Count);
        Assert.Equal("Slide 1", loaded.Slides[0].Title);
        Assert.Equal("Slide 2", loaded.Slides[1].Title);
        Assert.Single(loaded.Slides[1].Shapes);
        Assert.Contains("Line 1", loaded.Slides[1].Shapes[0].Lines);
        Assert.Contains("Line 2", loaded.Slides[1].Shapes[0].Lines);

        // Assert: Markdown export contains expected content
        Assert.Contains("## Slide 1", markdown);
        Assert.Contains("## Slide 2", markdown);
        Assert.Contains("- Line 1", markdown);
        Assert.Contains("- Line 2", markdown);
    }

    #endregion
}