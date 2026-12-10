using System.Globalization;
using System.Text;

namespace OfficeForge.Models;

public enum CellValueKind
{
    Empty,
    Text,
    Number,
    Boolean,
    DateTime,
    Formula
}

public readonly record struct CellValue
{
    public CellValueKind Kind { get; }
    public string? Text { get; }
    public double Number { get; }
    public bool Boolean { get; }
    public DateTime DateTime { get; }
    public string? Formula { get; }

    private CellValue(CellValueKind kind, string? text = null, double number = 0, bool boolean = false, DateTime dateTime = default, string? formula = null)
    {
        Kind = kind;
        Text = text;
        Number = number;
        Boolean = boolean;
        DateTime = dateTime;
        Formula = formula;
    }

    public static CellValue Empty { get; } = new(CellValueKind.Empty);

    /// <summary>
    /// Creates a text cell value from the specified string.
    /// </summary>
    /// <param name="text">The text value. Cannot be <c>null</c>.</param>
    /// <returns>A <see cref="CellValue"/> of kind <see cref="CellValueKind.Text"/>.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="text"/> is <c>null</c>.</exception>
    public static CellValue FromText(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return new(CellValueKind.Text, text: SanitizeForXml(text));
    }

    /// <summary>
    /// Creates a numeric cell value from the specified number.
    /// </summary>
    /// <param name="number">The numeric value.</param>
    /// <returns>A <see cref="CellValue"/> of kind <see cref="CellValueKind.Number"/>.</returns>
    public static CellValue FromNumber(double number) => new(CellValueKind.Number, number: number);

    /// <summary>
    /// Creates a boolean cell value from the specified value.
    /// </summary>
    /// <param name="value">The boolean value.</param>
    /// <returns>A <see cref="CellValue"/> of kind <see cref="CellValueKind.Boolean"/>.</returns>
    public static CellValue FromBoolean(bool value) => new(CellValueKind.Boolean, boolean: value);

    /// <summary>
    /// Creates a date/time cell value from the specified value.
    /// </summary>
    /// <param name="value">The date/time value.</param>
    /// <returns>A <see cref="CellValue"/> of kind <see cref="CellValueKind.DateTime"/>.</returns>
    public static CellValue FromDateTime(DateTime value) => new(CellValueKind.DateTime, dateTime: value);

    /// <summary>
    /// Creates a formula cell value from the specified formula string.
    /// </summary>
    /// <param name="formula">The formula text (without leading '='). Cannot be <c>null</c>.</param>
    /// <returns>A <see cref="CellValue"/> of kind <see cref="CellValueKind.Formula"/>.</returns>
    /// <exception cref="ArgumentNullException">Thrown when <paramref name="formula"/> is <c>null</c>.</exception>
    public static CellValue FromFormula(string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return new(CellValueKind.Formula, formula: formula);
    }

    public bool IsEmpty => Kind == CellValueKind.Empty;

    public override string ToString() => Kind switch
    {
        CellValueKind.Text => Text ?? string.Empty,
        CellValueKind.Number => Number.ToString(CultureInfo.InvariantCulture),
        CellValueKind.Boolean => Boolean ? "TRUE" : "FALSE",
        CellValueKind.DateTime => DateTime.ToString("O", CultureInfo.InvariantCulture),
        CellValueKind.Formula => $"={Formula}",
        _ => string.Empty
    };

    /// <summary>
    /// Removes characters that are not valid in XML 1.0 (control characters 0x00-0x08, 0x0B-0x0C, 0x0E-0x1F).
    /// Valid characters: #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
    /// </summary>
    private static string SanitizeForXml(string input)
    {
        if (string.IsNullOrEmpty(input))
            return input;

        var sb = new StringBuilder(input.Length);
        foreach (var c in input)
        {
            // XML 1.0 valid chars: #x9 (tab), #xA (LF), #xD (CR), #x20-#xD7FF, #xE000-#xFFFD, #x10000-#x10FFFF
            // Invalid: #x00-#x08, #x0B-#x0C, #x0E-#x1F
            if (c == '\t' || c == '\n' || c == '\r' || c >= ' ')
            {
                sb.Append(c);
            }
            // Skip invalid control characters silently
        }
        return sb.ToString();
    }
}
