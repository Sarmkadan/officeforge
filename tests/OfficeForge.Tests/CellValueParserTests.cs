using OfficeForge.Cli;
using OfficeForge.Models;
using Xunit;

namespace OfficeForge.Tests;

public class CellValueParserTests
{
    [Theory]
    [InlineData("1234.5", 1234.5)]
    [InlineData("-0.25", -0.25)]
    [InlineData("1e3", 1000.0)]
    [InlineData(" 42 ", 42.0)]
    public void Parse_FiniteDecimal_ReturnsNumber(string input, double expected)
    {
        // Arrange
        // Act
        var result = CellValueParser.Parse(input);

        // Assert
        Assert.Equal(CellValueKind.Number, result.Kind);
        Assert.Equal(expected, result.Number);
    }

    [Theory]
    [InlineData("NaN")]
    [InlineData("Infinity")]
    [InlineData("-Infinity")]
    [InlineData("1e400")]
    [InlineData("1,000")]
    public void Parse_NonFiniteOrGroupedNumber_ReturnsText(string input)
    {
        // Arrange
        // Act
        var result = CellValueParser.Parse(input);

        // Assert
        Assert.Equal(CellValueKind.Text, result.Kind);
        Assert.Equal(input, result.Text);
    }

    [Fact]
    public void Parse_LeadingEquals_ReturnsFormula()
    {
        // Arrange
        // Act
        var result = CellValueParser.Parse("=SUM(A1:A2)");

        // Assert
        Assert.Equal(CellValueKind.Formula, result.Kind);
        Assert.Equal("SUM(A1:A2)", result.Formula);
    }

    [Fact]
    public void Parse_BooleanText_ReturnsBoolean()
    {
        // Arrange
        // Act
        var result = CellValueParser.Parse("TRUE");

        // Assert
        Assert.Equal(CellValueKind.Boolean, result.Kind);
        Assert.True(result.Boolean);
    }
}
