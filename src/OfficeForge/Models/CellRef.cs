using System.Globalization;

namespace OfficeForge.Models;

public readonly record struct CellRef(int Row, int Column)
{
	/// <summary>
	/// Maximum number of columns in Excel (XFD = 16384).
	/// </summary>
	public const int MaxColumns = 16384;

	/// <summary>
	/// Maximum number of rows in Excel (1048576).
	/// </summary>
	public const int MaxRows = 1048576;

	public string ToA1() => $"{ColumnName(Column)}{Row}";

	/// <summary>
	/// Parses an A1-style cell reference (e.g., "A1", "B2", "AA100", "XFD1048576").
	/// </summary>
	/// <param name="a1">The A1-style cell reference to parse.</param>
	/// <returns>A <see cref="CellRef"/> representing the parsed cell reference.</returns>
	/// <exception cref="ArgumentNullException">Thrown when <paramref name="a1"/> is null.</exception>
	/// <exception cref="ArgumentException">Thrown when <paramref name="a1"/> is empty or whitespace.</exception>
	/// <exception cref="FormatException">Thrown when <paramref name="a1"/> is not a valid A1-style cell reference.
	/// This includes:
	/// - Invalid format (e.g., "1A", "A", "A:", "A+5", "A 5")
	/// - Row or column out of Excel range (row &lt; 1 or row &gt; 1048576, column &lt; 1 or column &gt; 16384)
	/// </exception>
	public static CellRef Parse(string a1)
	{
		ArgumentException.ThrowIfNullOrWhiteSpace(a1);

		var error = ParseCore(a1, out var cell);
		if (error is not null)
		{
			throw new FormatException(error);
		}

		return cell;
	}

	/// <summary>
	/// Attempts to parse an A1-style cell reference without throwing.
	/// </summary>
	/// <param name="a1">The A1-style cell reference to parse. May be null.</param>
	/// <param name="cell">The parsed reference on success; <c>default</c> otherwise.</param>
	/// <returns><c>true</c> if <paramref name="a1"/> is a valid reference; <c>false</c> for null, empty, whitespace, or invalid input.</returns>
	public static bool TryParse(string? a1, out CellRef cell)
	{
		if (string.IsNullOrWhiteSpace(a1))
		{
			cell = default;
			return false;
		}

		return ParseCore(a1, out cell) is null;
	}

	/// <summary>
	/// Shared parser. Returns null on success or the error message on failure; <paramref name="cell"/> is <c>default</c> on failure.
	/// </summary>
	private static string? ParseCore(string a1, out CellRef cell)
	{
		cell = default;

		var i = 0;
		var col = 0;
		while (i < a1.Length && char.IsAsciiLetter(a1[i]))
		{
			col = col * 26 + (char.ToUpperInvariant(a1[i]) - 'A' + 1);
			if (col > MaxColumns)
			{
				return $"Invalid cell reference '{a1}': column exceeds maximum Excel column XFD ({MaxColumns}).";
			}

			i++;
		}

		if (i == 0)
		{
			return $"Invalid cell reference '{a1}': missing column letters.";
		}

		if (i == a1.Length)
		{
			return $"Invalid cell reference '{a1}': missing row number.";
		}

		// Digits only: rejects signs, embedded or trailing whitespace, and non-ASCII digits.
		if (!int.TryParse(a1.AsSpan(i), NumberStyles.None, CultureInfo.InvariantCulture, out var row) || row < 1)
		{
			return $"Invalid cell reference '{a1}': row must be a positive integer.";
		}

		if (row > MaxRows)
		{
			return $"Invalid cell reference '{a1}': row {row} exceeds maximum Excel row of {MaxRows}.";
		}

		cell = new CellRef(row, col);
		return null;
	}

	public static string ColumnName(int column)
	{
		ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
		var name = string.Empty;
		while (column > 0)
		{
			column--;
			name = (char)('A' + column % 26) + name;
			column /= 26;
		}
		return name;
	}

	public override string ToString() => ToA1();
}