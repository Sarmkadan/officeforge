using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeForge.Models;
using A = DocumentFormat.OpenXml.Drawing;
using OfficeForge.Internal;

namespace OfficeForge.Slides;

/// <summary>
/// Reads a PowerPoint presentation (<c>.pptx</c>) and produces a <see cref="PresentationModel"/>.
/// </summary>
public sealed class PptxReader : IDocumentReader<PresentationModel>, IEquatable<PptxReader>
{
    private readonly ReaderOptions _defaultOptions;

    /// <summary>
    /// Initializes a new instance of <see cref="PptxReader"/> using the default <see cref="ReaderOptions"/>.
    /// </summary>
    public PptxReader() : this(ReaderOptions.Default) { }

    /// <summary>
    /// Initializes a new instance of <see cref="PptxReader"/> with the specified <paramref name="options"/>.
    /// </summary>
    /// <param name="options">The options that control size and entry limits.</param>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="options"/> is <c>null</c>.</exception>
    public PptxReader(ReaderOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        _defaultOptions = options.Snapshot();
    }

    /// <inheritdoc />
    public PresentationModel Read(Stream stream) => Read(stream, _defaultOptions);

    /// <inheritdoc />
    public PresentationModel Read(Stream stream, ReaderOptions options)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();

        using var buffered = stream.CanSeek ? null : ZipPackageGuard.BufferBounded(stream, options);
        var package = buffered ?? stream;
        ZipPackageGuard.Validate(package, options);

        PresentationDocument document;
        try
        {
            document = PresentationDocument.Open(package, false);
        }
        catch (OpenXmlPackageException ex)
        {
            throw new OfficeForgeFormatException("The document is not a valid PowerPoint document.", ex);
        }

        using (document)
        {
            var presentationPart = document.PresentationPart ?? throw new InvalidDataException("Presentation part missing.");

            // Presentation part size check
            {
                using var partStream = presentationPart.GetStream();
                var partLength = partStream.Length;
                if (options.MaxPartSize > 0 && partLength > options.MaxPartSize)
                {
                    throw new DocumentTooLargeException(
                        $"Presentation part exceeds maximum size limit of {options.MaxPartSize} bytes (actual: {partLength} bytes).")
                    {
                        LimitType = DocumentTooLargeException.SizeLimitType.MaxPartSize,
                        MaxLimit = options.MaxPartSize,
                        ActualValue = partLength,
                        PartName = "Presentation"
                    };
                }
            }

            var model = new PresentationModel();
            var slideIds = presentationPart.Presentation.SlideIdList?.Elements<SlideId>() ?? [];

            foreach (var slideId in slideIds)
            {
                if (slideId.RelationshipId?.Value is not { } relId) continue;
                if (presentationPart.GetPartById(relId) is not SlidePart slidePart) continue;

                // Slide part size check
                {
                    using var slideStream = slidePart.GetStream();
                    var slideLength = slideStream.Length;
                    if (options.MaxPartSize > 0 && slideLength > options.MaxPartSize)
                    {
                        throw new DocumentTooLargeException(
                            $"Slide part exceeds maximum size limit of {options.MaxPartSize} bytes (actual: {slideLength} bytes).")
                        {
                            LimitType = DocumentTooLargeException.SizeLimitType.MaxPartSize,
                            MaxLimit = options.MaxPartSize,
                            ActualValue = slideLength,
                            PartName = $"Slide {slideId.Id}"
                        };
                    }
                }

                var slide = model.AddSlide();
                foreach (var shape in slidePart.Slide.Descendants<Shape>())
                {
                    var lines = shape.TextBody?.Descendants<A.Paragraph>()
                        .SelectMany(p => p.Descendants<A.Text>()
                            .Select(t => t.Text)
                            .SelectMany(text => text.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries)))
                        .Where(l => l.Length > 0)
                        .ToList() ?? [];

                    if (lines.Count == 0) continue;

                    var placeholder = shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?
                        .PlaceholderShape?.Type?.Value;

                    if (slide.Title is null && (placeholder == PlaceholderValues.Title || placeholder == PlaceholderValues.CenteredTitle))
                    {
                        slide.Title = string.Join(" ", lines);
                        continue;
                    }

                    var shapeText = new ShapeTextModel { Name = shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value };
                    shapeText.Lines.AddRange(lines);
                    slide.Shapes.Add(shapeText);
                }
            }

            return model;
        }
    }

    /// <inheritdoc />
    public PresentationModel Read(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrEmpty(path);
        PathGuard.Validate(path);
        using var stream = File.OpenRead(path);
        return Read(stream);
    }

    /// <inheritdoc />
    public PresentationModel Read(string path, ReaderOptions options)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrEmpty(path);
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();
        PathGuard.Validate(path);

        using var stream = File.OpenRead(path);
        return Read(stream, options);
    }

    // IEquatable implementation
    public bool Equals(PptxReader? other)
    {
        if (ReferenceEquals(null, other)) return false;
        if (ReferenceEquals(this, other)) return true;
        return _defaultOptions.Limits.Equals(other._defaultOptions.Limits);
    }

    public override bool Equals(object? obj) => Equals(obj as PptxReader);

    public override int GetHashCode() => _defaultOptions.Limits.GetHashCode();

    public static bool operator ==(PptxReader? left, PptxReader? right) => EqualityComparer<PptxReader>.Default.Equals(left, right);

    public static bool operator !=(PptxReader? left, PptxReader? right) => !(left == right);
}
