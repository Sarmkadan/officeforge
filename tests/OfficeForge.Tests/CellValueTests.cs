using System;
using OfficeForge.Models;
using Xunit;

namespace OfficeForge.Tests;

/// <summary>
/// Tests for <see cref="CellValue"/> factory methods and edge cases.
/// </summary>
public class CellValueTests
{
    [Fact]
    public void FromText_Null_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => CellValue.FromText(null!));
    }

    [Fact]
    public void FromText_EmptyString_ReturnsTextKindWithEmptyString()
    {
        var value = CellValue.FromText(string.Empty);

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal(string.Empty, value.Text);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromText_NormalString_ReturnsTextKindWithValue()
    {
        var value = CellValue.FromText("hello");

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("hello", value.Text);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromText_XmlSpecialCharacters_Preserved()
    {
        var input = "<>&\n\r\t";
        var value = CellValue.FromText(input);

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal(input, value.Text);
    }

    [Fact]
    public void FromText_ControlCharacters_Removed()
    {
        var input = "\x00\x01\x02\x03\x04\x05\x06\x07\x08\x0B\x0C\x0E\x0F\x1F";
        var value = CellValue.FromText(input);

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal(string.Empty, value.Text);
    }

    [Fact]
    public void FromText_MixedControlCharacters_OnlyValidCharsRemain()
    {
        var input = "hello\x00world\x01test";
        var value = CellValue.FromText(input);

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal("helloworldtest", value.Text);
    }

    [Fact]
    public void FromText_UnicodeCharacters_Preserved()
    {
        var input = "🎉😀中文";
        var value = CellValue.FromText(input);

        Assert.Equal(CellValueKind.Text, value.Kind);
        Assert.Equal(input, value.Text);
    }

    [Fact]
    public void FromFormula_Null_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => CellValue.FromFormula(null!));
    }

    [Fact]
    public void FromFormula_EmptyString_ReturnsFormulaKindWithEmptyString()
    {
        var value = CellValue.FromFormula(string.Empty);

        Assert.Equal(CellValueKind.Formula, value.Kind);
        Assert.Equal(string.Empty, value.Formula);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromFormula_NormalString_ReturnsFormulaKindWithValue()
    {
        var value = CellValue.FromFormula("SUM(A1:A10)");

        Assert.Equal(CellValueKind.Formula, value.Kind);
        Assert.Equal("SUM(A1:A10)", value.Formula);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromNumber_ReturnsNumberKindWithValue()
    {
        var value = CellValue.FromNumber(123.45);

        Assert.Equal(CellValueKind.Number, value.Kind);
        Assert.Equal(123.45, value.Number);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromBoolean_ReturnsBooleanKindWithValue()
    {
        var value = CellValue.FromBoolean(true);

        Assert.Equal(CellValueKind.Boolean, value.Kind);
        Assert.True(value.Boolean);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void FromDateTime_ReturnsDateTimeKindWithValue()
    {
        var dt = new DateTime(2026, 3, 15, 10, 30, 0);
        var value = CellValue.FromDateTime(dt);

        Assert.Equal(CellValueKind.DateTime, value.Kind);
        Assert.Equal(dt, value.DateTime);
        Assert.False(value.IsEmpty);
    }

    [Fact]
    public void Empty_ReturnsEmptyKind()
    {
        var value = CellValue.Empty;

        Assert.Equal(CellValueKind.Empty, value.Kind);
        Assert.True(value.IsEmpty);
    }

    [Fact]
    public void ToString_Text_ReturnsText()
    {
        var value = CellValue.FromText("hello");
        Assert.Equal("hello", value.ToString());
    }

    [Fact]
    public void ToString_Number_ReturnsInvariantString()
    {
        var value = CellValue.FromNumber(123.45);
        Assert.Equal("123.45", value.ToString());
    }

    [Fact]
    public void ToString_Boolean_ReturnsTrueOrFalse()
    {
        Assert.Equal("TRUE", CellValue.FromBoolean(true).ToString());
        Assert.Equal("FALSE", CellValue.FromBoolean(false).ToString());
    }

    [Fact]
    public void ToString_DateTime_ReturnsIso8601()
    {
        var dt = new DateTime(2026, 3, 15, 10, 30, 0);
        var value = CellValue.FromDateTime(dt);
        Assert.Equal("2026-03-15T10:30:00.0000000", value.ToString());
    }

    [Fact]
    public void ToString_Formula_ReturnsWithEqualsPrefix()
    {
        var value = CellValue.FromFormula("SUM(A1:A10)");
        Assert.Equal("=SUM(A1:A10)", value.ToString());
    }

    [Fact]
    public void ToString_Empty_ReturnsEmptyString()
    {
        var value = CellValue.Empty;
        Assert.Equal(string.Empty, value.ToString());
    }
}