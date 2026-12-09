using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Text.Json;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using OfficeForge.Models;
using OfficeForge.Words;

namespace OfficeForge.Export;

/// <summary>
/// Exports a <see cref="DocumentModel"/> to various textual representations and logs export progress.
/// </summary>
/// <remarks>
/// The exporter is stateless apart from the injected logger. Without a logger, events are discarded.
/// Logged events: <c>DocumentExportStarted</c> (1), <c>DocumentExportCompleted</c> (2) and
/// <c>UnsupportedParagraphSkipped</c> (3, warning).
/// </remarks>
public sealed partial class DocumentExporter : IDocumentExporter<DocumentModel>
{
    private readonly ILogger<DocumentExporter> _logger;

    /// <summary>
    /// Initializes a new exporter.
    /// </summary>
    /// <param name="logger">Optional logger for export events. Defaults to a logger that discards all events.</param>
    public DocumentExporter(ILogger<DocumentExporter>? logger = null)
    {
        _logger = logger ?? NullLogger<DocumentExporter>.Instance;
    }

    /// <summary>
    /// Exports the supplied <paramref name="model"/> using the specified <paramref name="format"/>.
    /// </summary>
    /// <param name="model">The document model to export.</param>
    /// <param name="format">The desired export format.</param>
    /// <returns>The exported string.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="model"/> is <c>null</c>.</exception>
    public string Export(DocumentModel model, ExportFormat format)
    {
        ExporterValidation.ValidateModel(model, nameof(model));
        return format switch
        {
            ExportFormat.Markdown => ToMarkdown(model),
            ExportFormat.Json => ToJson(model),
            _ => Render(model, ExportFormat.Text, static m => m.ToPlainText())
        };
    }

    /// <summary>
    /// Reads a document from <paramref name="path"/> and exports it using <paramref name="format"/>.
    /// </summary>
    /// <param name="path">The path to the document file.</param>
    /// <param name="format">The desired export format.</param>
    /// <returns>The exported string.</returns>
    /// <exception cref="ArgumentException">Thrown when <paramref name="path"/> is null, empty or whitespace.</exception>
    public string Export(string path, ExportFormat format)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Export(new DocxReader().Read(path), format);
    }

    /// <summary>
    /// Reads a document from <paramref name="stream"/> and exports it using <paramref name="format"/>.
    /// </summary>
    /// <param name="stream">The stream containing the document data.</param>
    /// <param name="format">The desired export format.</param>
    /// <returns>The exported string.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="stream"/> is <c>null</c>.</exception>
    public string Export(Stream stream, ExportFormat format)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return Export(new DocxReader().Read(stream), format);
    }

    /// <summary>
    /// Exports the document as Markdown.
    /// </summary>
    /// <param name="document">The document to export.</param>
    /// <returns>Markdown representation.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="document"/> is <c>null</c>.</exception>
    public string ToMarkdown(DocumentModel document) => Render(document, ExportFormat.Markdown, RenderMarkdown);

    /// <summary>
    /// Exports the document as JSON.
    /// </summary>
    /// <param name="document">The document to export.</param>
    /// <returns>JSON representation.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="document"/> is <c>null</c>.</exception>
    public string ToJson(DocumentModel document) => Render(document, ExportFormat.Json, RenderJson);

    private string Render(DocumentModel document, ExportFormat format, Func<DocumentModel, string> render)
    {
        ExporterValidation.ValidateModel(document, nameof(document));
        var started = Stopwatch.GetTimestamp();
        LogExportStarted(_logger, format, document.Paragraphs.Count);
        var output = render(document);
        LogExportCompleted(
            _logger,
            format,
            document.Paragraphs.Count,
            Stopwatch.GetElapsedTime(started).TotalMilliseconds,
            output.Length);
        return output;
    }

    private string RenderMarkdown(DocumentModel document)
    {
        var sb = new StringBuilder();
        foreach (var paragraph in SupportedParagraphs(document))
        {
            var text = string.Concat(paragraph.Runs.Select(FormatRun));
            if (paragraph.Kind == ParagraphKind.Heading)
                text = new string('#', Math.Clamp(paragraph.HeadingLevel, 1, 6)) + " " + text;
            else if (paragraph.Kind == ParagraphKind.ListItem)
                text = "- " + text;
            sb.AppendLine(text);
            sb.AppendLine();
        }
        return sb.ToString();
    }

    private string RenderJson(DocumentModel document)
    {
        var payload = SupportedParagraphs(document).Select(p => new
        {
            kind = p.Kind.ToString(),
            headingLevel = p.HeadingLevel,
            text = p.Text
        });
        return JsonSerializer.Serialize(payload, JsonOptions.Indented);
    }

    /// <summary>
    /// Yields paragraphs whose kind is known to the exporters; paragraphs with an unknown kind are skipped with a warning.
    /// </summary>
    private IEnumerable<ParagraphModel> SupportedParagraphs(DocumentModel document)
    {
        for (var index = 0; index < document.Paragraphs.Count; index++)
        {
            var paragraph = document.Paragraphs[index];
            if (Enum.IsDefined(paragraph.Kind))
            {
                yield return paragraph;
                continue;
            }

            LogUnsupportedParagraphSkipped(_logger, index, paragraph.Kind);
        }
    }

    private static string FormatRun(RunModel run) => run.Style switch
    {
        { Bold: true, Italic: true } => $"***{run.Text}***",
        { Bold: true } => $"**{run.Text}**",
        { Italic: true } => $"*{run.Text}*",
        _ => run.Text
    };

    [LoggerMessage(
        EventId = 1,
        EventName = "DocumentExportStarted",
        Level = LogLevel.Information,
        Message = "Document export started: format={Format}, paragraphs={ParagraphCount}")]
    private static partial void LogExportStarted(ILogger logger, ExportFormat format, int paragraphCount);

    [LoggerMessage(
        EventId = 2,
        EventName = "DocumentExportCompleted",
        Level = LogLevel.Information,
        Message = "Document export completed: format={Format}, paragraphs={ParagraphCount}, elapsedMs={ElapsedMs}, outputCharacters={OutputCharacters}")]
    private static partial void LogExportCompleted(ILogger logger, ExportFormat format, int paragraphCount, double elapsedMs, int outputCharacters);

    [LoggerMessage(
        EventId = 3,
        EventName = "UnsupportedParagraphSkipped",
        Level = LogLevel.Warning,
        Message = "Skipped unsupported paragraph at index {Index} with kind {Kind}")]
    private static partial void LogUnsupportedParagraphSkipped(ILogger logger, int index, ParagraphKind kind);
}
