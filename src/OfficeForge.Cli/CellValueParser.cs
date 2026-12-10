using System.Globalization;
using OfficeForge.Models;

namespace OfficeForge.Cli;

internal static class CellValueParser
{
    /// <summary>
    /// Converts a command-line argument into a cell value. Leading <c>=</c> yields a formula, <c>true</c>/<c>false</c>
    /// (case-insensitive) a boolean, plain decimal or exponent notation a number, and anything else text.
    /// </summary>
    /// <param name="value">The raw argument text.</param>
    /// <returns>A formula, boolean, number or text cell value.</returns>
    /// <remarks>
    /// Thousands separators are not accepted, so <c>1,000</c> stays text. <c>NaN</c>, <c>Infinity</c> and
    /// out-of-range exponents such as <c>1e400</c> are also kept as text because they are not finite numbers.
    /// </remarks>
    internal static CellValue Parse(string value)
    {
        if (value.StartsWith('=')) return CellValue.FromFormula(value[1..]);
        if (bool.TryParse(value, out var b)) return CellValue.FromBoolean(b);
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) && double.IsFinite(n))
            return CellValue.FromNumber(n);
        return CellValue.FromText(value);
    }
}
