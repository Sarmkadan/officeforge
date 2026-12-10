using System.Globalization;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeForge.Models;
using System.Collections.Generic;
using OfficeForge.Internal;

namespace OfficeForge.Spreadsheets;

public sealed class XlsxReader : IDocumentReader<WorkbookModel>, IEquatable<XlsxReader>
{
    /// <inheritdoc />
    public WorkbookModel Read(Stream stream)
    {
        return Read(stream, ReaderOptions.Default);
    }

    /// <inheritdoc />
    public WorkbookModel Read(Stream stream, ReaderOptions options)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(options);

        options.Validate();

        using var buffered = stream.CanSeek ? null : ZipPackageGuard.BufferBounded(stream, options);
        var package = buffered ?? stream;
        ZipPackageGuard.Validate(package, options);

        SpreadsheetDocument document;
        try
        {
            document = SpreadsheetDocument.Open(package, false);
        }
        catch (OpenXmlPackageException ex)
        {
            throw new OfficeForgeFormatException("The document is not a valid Excel document.", ex);
        }

        using (document)
        {
            var workbookPart = document.WorkbookPart ?? throw new InvalidDataException("Workbook part missing.");

            // Check workbook part size
            {
                using var partStream = workbookPart.GetStream();
                var partLength = partStream.Length;
                if (options.MaxPartSize > 0 && partLength > options.MaxPartSize)
                {
                    throw new DocumentTooLargeException(
                        $"Workbook part exceeds maximum size limit of {options.MaxPartSize} bytes (actual: {partLength} bytes).")
                    {
                        LimitType = DocumentTooLargeException.SizeLimitType.MaxPartSize,
                        MaxLimit = options.MaxPartSize,
                        ActualValue = partLength,
                        PartName = "Workbook"
                    };
                }
            }

            var sharedStrings = workbookPart.SharedStringTablePart?.SharedStringTable?
                .Elements<SharedStringItem>().Select(i => i.InnerText).ToArray() ?? [];
            var model = new WorkbookModel();
            foreach (var sheet in workbookPart.Workbook.Descendants<Sheet>())
            {
                if (sheet.Id?.Value is not { } relId || sheet.Name?.Value is not { } name) continue;
                if (workbookPart.GetPartById(relId) is not WorksheetPart worksheetPart) continue;

                // Check worksheet part size
                {
                    using var sheetStream = worksheetPart.GetStream();
                    var sheetLength = sheetStream.Length;
                    if (options.MaxPartSize > 0 && sheetLength > options.MaxPartSize)
                    {
                        throw new DocumentTooLargeException(
                            $"Worksheet '{name}' part exceeds maximum size limit of {options.MaxPartSize} bytes (actual: {sheetLength} bytes).")
                        {
                            LimitType = DocumentTooLargeException.SizeLimitType.MaxPartSize,
                            MaxLimit = options.MaxPartSize,
                            ActualValue = sheetLength,
                            PartName = $"Worksheet '{name}'"
                        };
                    }
                }

                var sheetModel = model.AddSheet(name);
                foreach (var cell in worksheetPart.Worksheet.Descendants<Cell>())
                {
                    if (cell.CellReference?.Value is not { } reference) continue;
                    if (!CellRef.TryParse(reference, out var cellRef)) continue;
                    var value = ConvertCell(cell, sharedStrings);
                    if (!value.IsEmpty) sheetModel[cellRef] = value;
                }
            }
            return model;
        }
    }

    /// <inheritdoc />
    public WorkbookModel Read(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrEmpty(path);
        PathGuard.Validate(path);
        using var stream = File.OpenRead(path);
        return Read(stream);
    }

    /// <inheritdoc />
    public WorkbookModel Read(string path, ReaderOptions options)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrEmpty(path);
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();
        PathGuard.Validate(path);

        using var stream = File.OpenRead(path);
        return Read(stream, options);
    }

    private static Models.CellValue ConvertCell(Cell cell, string[] sharedStrings)
    {
        if (cell.CellFormula?.Text is { Length: > 0 } formula)
            return Models.CellValue.FromFormula(formula);
        var raw = cell.CellValue?.InnerText;
        if (string.IsNullOrEmpty(raw) && cell.DataType?.Value != CellValues.InlineString)
            return Models.CellValue.Empty;
        var type = cell.DataType?.Value;
        if (type == CellValues.SharedString)
            return int.TryParse(raw, out var index) && index >= 0 && index < sharedStrings.Length
                ? Models.CellValue.FromText(sharedStrings[index])
                : Models.CellValue.Empty;
        if (type == CellValues.Boolean)
            return Models.CellValue.FromBoolean(raw == "1");
        if (type == CellValues.String || type == CellValues.InlineString)
            return Models.CellValue.FromText(type == CellValues.InlineString ? cell.InnerText : raw ?? string.Empty);
        if (type == CellValues.Date && DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var date))
            return Models.CellValue.FromDateTime(date);
        return double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            ? Models.CellValue.FromNumber(number)
            : Models.CellValue.FromText(raw ?? string.Empty);
    }

    // IEquatable<XlsxReader> implementation
    public bool Equals(XlsxReader? other)
    {
        // XlsxReader has no instance state; all instances are considered equal.
        return other is not null;
    }

    public override bool Equals(object? obj) => Equals(obj as XlsxReader);

    public override int GetHashCode() => HashCode.Combine(typeof(XlsxReader));

    public static bool operator ==(XlsxReader? left, XlsxReader? right) => EqualityComparer<XlsxReader>.Default.Equals(left, right);

    public static bool operator !=(XlsxReader? left, XlsxReader? right) => !(left == right);
}
