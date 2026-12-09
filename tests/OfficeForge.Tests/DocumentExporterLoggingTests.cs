using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Extensions.Logging;
using OfficeForge.Export;
using OfficeForge.Models;
using Xunit;

namespace OfficeForge.Tests;

/// <summary>
/// Verifies the structured log events emitted by <see cref="DocumentExporter"/>.
/// </summary>
public class DocumentExporterLoggingTests
{
    private const int StartedEventId = 1;
    private const int CompletedEventId = 2;
    private const int SkippedEventId = 3;

    private static DocumentModel CreateDocument()
    {
        var doc = new DocumentModel();
        var heading = doc.AddParagraph("Title");
        heading.Kind = ParagraphKind.Heading;
        heading.HeadingLevel = 1;
        doc.AddParagraph("Body text");
        return doc;
    }

    [Fact]
    public void ToMarkdown_WithLogger_EmitsStartedAndCompletedEvents()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);
        var doc = CreateDocument();

        // Act
        var output = exporter.ToMarkdown(doc);

        // Assert
        var started = Assert.Single(logger.Entries, e => e.EventId.Id == StartedEventId);
        Assert.Equal(LogLevel.Information, started.Level);
        Assert.Equal("DocumentExportStarted", started.EventId.Name);
        Assert.Equal(ExportFormat.Markdown, started.Properties["Format"]);
        Assert.Equal(2, started.Properties["ParagraphCount"]);

        var completed = Assert.Single(logger.Entries, e => e.EventId.Id == CompletedEventId);
        Assert.Equal(LogLevel.Information, completed.Level);
        Assert.Equal("DocumentExportCompleted", completed.EventId.Name);
        Assert.Equal(ExportFormat.Markdown, completed.Properties["Format"]);
        Assert.Equal(2, completed.Properties["ParagraphCount"]);
        Assert.True(Convert.ToDouble(completed.Properties["ElapsedMs"]) >= 0);
        Assert.Equal(output.Length, completed.Properties["OutputCharacters"]);
    }

    [Fact]
    public void Export_Json_EmitsEventsWithJsonFormat()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);
        var doc = CreateDocument();

        // Act
        exporter.Export(doc, ExportFormat.Json);

        // Assert
        var started = Assert.Single(logger.Entries, e => e.EventId.Id == StartedEventId);
        Assert.Equal(ExportFormat.Json, started.Properties["Format"]);
        var completed = Assert.Single(logger.Entries, e => e.EventId.Id == CompletedEventId);
        Assert.Equal(ExportFormat.Json, completed.Properties["Format"]);
    }

    [Fact]
    public void Export_Text_EmitsCompletedEventWithOutputSize()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);
        var doc = CreateDocument();

        // Act
        var output = exporter.Export(doc, ExportFormat.Text);

        // Assert
        var completed = Assert.Single(logger.Entries, e => e.EventId.Id == CompletedEventId);
        Assert.Equal(ExportFormat.Text, completed.Properties["Format"]);
        Assert.Equal(output.Length, completed.Properties["OutputCharacters"]);
    }

    [Fact]
    public void ToMarkdown_UnknownParagraphKind_LogsWarningAndSkipsParagraph()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);
        var doc = CreateDocument();
        var unsupported = doc.AddParagraph("Hidden text");
        unsupported.Kind = (ParagraphKind)99;

        // Act
        var output = exporter.ToMarkdown(doc);

        // Assert
        Assert.DoesNotContain("Hidden text", output);
        Assert.Contains("Body text", output);
        var warning = Assert.Single(logger.Entries, e => e.EventId.Id == SkippedEventId);
        Assert.Equal(LogLevel.Warning, warning.Level);
        Assert.Equal("UnsupportedParagraphSkipped", warning.EventId.Name);
        Assert.Equal(2, warning.Properties["Index"]);
        Assert.Equal((ParagraphKind)99, warning.Properties["Kind"]);
    }

    [Fact]
    public void ToJson_UnknownParagraphKind_LogsWarningAndOmitsParagraph()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);
        var doc = new DocumentModel();
        doc.AddParagraph("Kept");
        doc.AddParagraph("Dropped").Kind = (ParagraphKind)42;

        // Act
        var json = exporter.ToJson(doc);

        // Assert
        Assert.Contains("Kept", json);
        Assert.DoesNotContain("Dropped", json);
        Assert.Single(logger.Entries, e => e.EventId.Id == SkippedEventId && e.Level == LogLevel.Warning);
    }

    [Fact]
    public void ToMarkdown_AllKindsKnown_EmitsNoWarnings()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);

        // Act
        exporter.ToMarkdown(CreateDocument());

        // Assert
        Assert.DoesNotContain(logger.Entries, e => e.Level == LogLevel.Warning);
    }

    [Fact]
    public void ToMarkdown_WithoutLogger_DoesNotThrow()
    {
        // Arrange
        var exporter = new DocumentExporter();

        // Act
        var output = exporter.ToMarkdown(CreateDocument());

        // Assert
        Assert.Contains("# Title", output);
    }

    [Fact]
    public void ToMarkdown_NullDocument_ThrowsAndEmitsNoEvents()
    {
        // Arrange
        var logger = new FakeLogger<DocumentExporter>();
        var exporter = new DocumentExporter(logger);

        // Act
        var ex = Assert.Throws<ArgumentNullException>(() => exporter.ToMarkdown(null!));

        // Assert
        Assert.Equal("document", ex.ParamName);
        Assert.Empty(logger.Entries);
    }

    /// <summary>
    /// Captures every log entry so tests can assert on emitted events and their structured properties.
    /// </summary>
    private sealed class FakeLogger<T> : ILogger<T>
    {
        public List<LogEntry> Entries { get; } = [];

        IDisposable? ILogger.BeginScope<TState>(TState state) => null;

        bool ILogger.IsEnabled(LogLevel logLevel) => true;

        void ILogger.Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception,
            Func<TState, Exception?, string> formatter)
        {
            var properties = state is IEnumerable<KeyValuePair<string, object?>> pairs
                ? pairs.Where(p => p.Key != "{OriginalFormat}").ToDictionary(p => p.Key, p => p.Value)
                : new Dictionary<string, object?>();
            Entries.Add(new LogEntry(logLevel, eventId, formatter(state, exception), properties));
        }
    }

    private sealed record LogEntry(
        LogLevel Level,
        EventId EventId,
        string Message,
        IReadOnlyDictionary<string, object?> Properties);
}
