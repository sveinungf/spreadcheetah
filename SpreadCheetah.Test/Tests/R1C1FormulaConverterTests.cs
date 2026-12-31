using SpreadCheetah.Formulas;

namespace SpreadCheetah.Test.Tests;

public static class R1C1FormulaConverterTests
{
    [Theory]
    // Absolute cell references (independent of anchor)
    [InlineData("R1C1", 1, 1, "$A$1")]
    [InlineData("R5C3", 1, 1, "$C$5")]
    [InlineData("R5C3", 9, 9, "$C$5")]
    // Relative cell references (depend on anchor)
    [InlineData("RC", 3, 2, "B3")]
    [InlineData("RC[-1]", 3, 2, "A3")]
    [InlineData("R[-1]C", 3, 2, "B2")]
    [InlineData("R[1]C[1]", 3, 2, "C4")]
    [InlineData("R[10]C[5]", 1, 1, "F11")]
    // Explicit plus sign in relative offset
    [InlineData("R[+1]C[+1]", 3, 2, "C4")]
    // Lowercase r/c are treated the same as uppercase
    [InlineData("rc[-1]", 3, 2, "A3")]
    [InlineData("r1c1", 1, 1, "$A$1")]
    // Mixed references
    [InlineData("R1C[1]", 3, 2, "C$1")]
    [InlineData("R[1]C1", 3, 2, "$A4")]
    // Column names beyond 'Z'
    [InlineData("R1C27", 1, 1, "$AA$1")]
    // Maximum row / column expansions
    [InlineData("R1048576", 1, 1, "$1048576:$1048576")]
    [InlineData("R1048576:R1048576", 1, 1, "$1048576:$1048576")]
    [InlineData("R", 1048576, 1, "1048576:1048576")]
    [InlineData("C16384", 1, 1, "$XFD:$XFD")]
    [InlineData("C16384:C16384", 1, 1, "$XFD:$XFD")]
    [InlineData("C", 1, 16384, "XFD:XFD")]
    [InlineData("R1048576C16384", 1, 1, "$XFD$1048576")]
    [InlineData("R1C16384", 1, 1, "$XFD$1")]
    // Whole row references
    [InlineData("R5", 3, 2, "$5:$5")]
    [InlineData("R[2]", 3, 2, "5:5")]
    [InlineData("R", 3, 2, "3:3")]
    // Whole column references
    [InlineData("C3", 3, 2, "$C:$C")]
    [InlineData("C[-1]", 3, 2, "A:A")]
    [InlineData("C", 3, 2, "B:B")]
    // Ranges
    [InlineData("R1C1:R2C2", 1, 1, "$A$1:$B$2")]
    [InlineData("RC:R[1]C[1]", 3, 2, "B3:C4")]
    [InlineData("R1:R3", 1, 1, "$1:$3")]
    [InlineData("C1:C3", 1, 1, "$A:$C")]
    public static void R1C1FormulaConverter_ToA1_Reference(string formula, int row, int column, string expected)
    {
        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, row, column);

        // Assert
        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData("SUM(RC[-2]:RC[-1])", 1, 3, "SUM(A1:B1)")]
    [InlineData("RC[-1]*RC[-2]", 5, 3, "B5*A5")]
    [InlineData("IF(RC[-1]>0,\"Yes\",\"No\")", 2, 2, "IF(A2>0,\"Yes\",\"No\")")]
    [InlineData("Sheet1!R1C1", 5, 5, "Sheet1!$A$1")]
    [InlineData("'My Sheet'!RC[-1]", 3, 2, "'My Sheet'!A3")]
    // Escaped single quote inside a quoted sheet name
    [InlineData("'O''Brien'!R1C1", 5, 5, "'O''Brien'!$A$1")]
    // An unquoted sheet name that itself looks like a reference must be left intact
    [InlineData("C5!RC[-1]", 3, 2, "C5!A3")]
    // A reference followed by ':' but not by another reference is not turned into a range
    [InlineData("R1C1:", 1, 1, "$A$1:")]
    [InlineData("R1C1:foo", 1, 1, "$A$1:foo")]
    // Function names must not be converted, but arguments should be converted
    [InlineData("ROUND(RC[-1],2)", 1, 3, "ROUND(B1,2)")]
    [InlineData("COUNT(RC)", 2, 2, "COUNT(B2)")]
    public static void R1C1FormulaConverter_ToA1_WithinExpression(string formula, int row, int column, string expected)
    {
        // Act
        var result = R1C1FormulaConverter.ToA1(formula, row, column);

        // Assert
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("")]
    // Quoted text that looks like references must not be converted
    [InlineData("\"RC[-1]\"")]
    [InlineData("\"R1C1\"")]
    // Escaped double quotes inside a string literal
    [InlineData("\"Total \"\"RC\"\" here\"")]
    // Unterminated string literal is left as-is
    [InlineData("\"unterminated")]
    // An R/C that is part of a longer identifier must not be converted
    [InlineData("FooR1C1")]
    // Malformed references are passed through unchanged
    [InlineData("R[1")]
    [InlineData("RC[")]
    public static void R1C1FormulaConverter_ToA1_DoesNotConvertNonReferences(string formula)
    {
        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, 3, 3);

        // Assert
        Assert.Equal(formula, actual);
    }

    [Theory]
    [InlineData("RC[-1]", 1, 1)] // Column 0 does not exist
    [InlineData("R[-1]C", 1, 1)] // Row 0 does not exist
    [InlineData("RC[1]", 1, 16384)] // Beyond last column
    [InlineData("R[1]C", 1048576, 1)] // Beyond last row
    [InlineData("R1C16385", 1, 1)] // Absolute column beyond the maximum
    [InlineData("R10000000C1", 1, 1)] // Absolute row beyond the maximum (number overflow cap)
    public static void R1C1FormulaConverter_ToA1_OutOfBoundsThrows(string formula, int row, int column)
    {
        // Act & Assert
        Assert.Throws<SpreadCheetahException>(() => R1C1FormulaConverter.ToA1(formula, row, column));
    }

    [Fact]
    public static void R1C1FormulaConverter_ToA1_ManyExpandingReferences_GrowsStackAllocatedBuffer()
    {
        // Input is within the 1024-char stackalloc threshold, but the output
        // (300 x 15 chars) far exceeds the initial n + 16 buffer.
        var formula = string.Join("+", Enumerable.Repeat("R", 300));
        var expected = string.Join("+", Enumerable.Repeat("1048576:1048576", 300));

        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, row: 1048576, column: 1);

        // Assert
        Assert.Equal(expected, actual);
    }

    [Fact]
    public static void R1C1FormulaConverter_ToA1_LongFormula_UsesRentedBuffer()
    {
        // Input is longer than the 1024-char stackalloc threshold.
        var formula = string.Join("+", Enumerable.Repeat("R1048576", 200));
        var expected = string.Join("+", Enumerable.Repeat("$1048576:$1048576", 200));

        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, row: 1, column: 1);

        // Assert
        Assert.Equal(expected, actual);
    }

    [Fact]
    public static void R1C1FormulaConverter_ToA1_LongStringLiteral_FollowedByReference()
    {
        // Input is within the 1024-char stackalloc threshold. The 20 expanding
        // "R1048576" references (+9 chars each) push _pos beyond n + 16 once
        // the remaining literal is reserved, so AppendDelimited's
        // EnsureCapacity must grow the stack-allocated buffer. The literal is
        // long enough that the prefix writes do not grow it first.
        var prefix = string.Join("+", Enumerable.Repeat("R1048576", 20));
        var expectedPrefix = string.Join("+", Enumerable.Repeat("$1048576:$1048576", 20));
        var literal = string.Concat(Enumerable.Repeat("R1C1 ", 60));
        var formula = $"{prefix}+\"{literal}\"+RC[-1]";
        Assert.True(formula.Length <= 1024);

        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, row: 3, column: 2);

        // Assert
        Assert.Equal($"{expectedPrefix}+\"{literal}\"+A3", actual);
    }

    [Fact]
    public static void R1C1FormulaConverter_ToA1_LongQuotedSheetName_FollowedByReference()
    {
        // Same setup as the string-literal test: within the stackalloc
        // threshold, with expanding references before the quoted sheet name
        // so AppendDelimited's capacity reservation must grow the buffer,
        // and a sheet name long enough that the prefix writes do not grow
        // it first.
        var prefix = string.Join("+", Enumerable.Repeat("R1048576", 20));
        var expectedPrefix = string.Join("+", Enumerable.Repeat("$1048576:$1048576", 20));
        var sheetName = string.Concat(Enumerable.Repeat("Sheet ", 40));
        var formula = $"{prefix}+'{sheetName}'!RC[-1]";
        Assert.True(formula.Length <= 1024);

        // Act
        var actual = R1C1FormulaConverter.ToA1(formula, row: 3, column: 2);

        // Assert
        Assert.Equal($"{expectedPrefix}+'{sheetName}'!A3", actual);
    }
}
