using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using SpreadCheetah.Styling;
using SpreadCheetah.Test.Extensions;
using SpreadCheetah.Test.Helpers;
using SpreadCheetah.Worksheets;
using System.IO.Compression;
using CellType = SpreadCheetah.Test.Helpers.CellType;
using CellValue = SpreadCheetah.Test.Helpers.CellValue;
using OpenXmlCell = DocumentFormat.OpenXml.Spreadsheet.Cell;
using OpenXmlCellValue = DocumentFormat.OpenXml.Spreadsheet.CellValues;
using SpreadsheetAssert = SpreadCheetah.TestHelpers.SpreadsheetAssert;
using Style = SpreadCheetah.Styling.Style;

namespace SpreadCheetah.Test.Tests;

public class SpreadsheetRowTests
{
    private static CancellationToken Token => TestContext.Current.CancellationToken;

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Spreadsheet_AddRow_ThrowsWhenNoWorksheet(bool hasWorksheet)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);

        if (hasWorksheet)
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        // Act
        var exception = await Record.ExceptionAsync(async () => await spreadsheet.AddRowAsync([], Token));

        // Assert
        Assert.NotEqual(hasWorksheet, exception is SpreadCheetahException);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Spreadsheet_AddRow_ThrowsWhenAlreadyFinished(bool finished)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        if (finished)
            await spreadsheet.FinishAsync(Token);

        // Act
        var exception = await Record.ExceptionAsync(async () => await spreadsheet.AddRowAsync([], Token));

        // Assert
        Assert.Equal(finished, exception != null);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_EmptyRow(CellType type, RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

            var addRowTask = type switch
            {
                CellType.Cell => spreadsheet.AddRowAsync(Enumerable.Empty<Cell>(), rowType),
                CellType.DataCell => spreadsheet.AddRowAsync(Enumerable.Empty<DataCell>(), rowType),
                CellType.StyledCell => spreadsheet.AddRowAsync(Enumerable.Empty<StyledCell>(), rowType),
                _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
            };

            // Act
            await addRowTask;
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        Assert.Empty(sheetPart.Worksheet!.Descendants<OpenXmlCell>());
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithoutValue(CellType type, RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cell = CellModel.Create(type, new CellValue());

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        Assert.Null(actualCell.DataType?.Value);
        Assert.Equal(string.Empty, actualCell.InnerText);
    }

    public static IEnumerable<string?> Strings() =>
    [
        "OneWord",
        "With whitespace",
        "With trailing whitespace ",
        " With leading whitespace",
        "With-Special!#¤%Characters",
        "With-Special<>&'\\Characters",
        "With\"Quotation\"Marks",
        "WithNorwegianCharactersÆØÅ",
        "With\ud83d\udc4dEmoji",
        "With🌉Emoji",
        "With\tValid\u007fControlCharacters",
        "WithCharacters\u00a0\u00c9\u00ffBetween160And255",
        "",
        null
    ];

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithStringValue(
        [CombinatorialMemberData(nameof(Strings))] string? value,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue(value));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].StringValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_PreserveStringWhitespace(
        bool withStyle,
        bool preserveStringWhitespace)
    {
        // Arrange
        const string value = "  Surrounded by whitespace  ";
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions
        {
            PreserveStringWhitespace = preserveStringWhitespace,
            BufferSize = SpreadCheetahOptions.MinimumBufferSize
        };

        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var styleId = withStyle ? spreadsheet.AddStyle(new Style { Font = { Bold = true } }) : null;
            StyledCell[] cells = [new(value, styleId)];

            // Act
            await spreadsheet.AddRowAsync(cells, Token);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var zip = await ZipArchive.CreateAsync(stream, Token);
        using var sheet1Xml = await zip.GetSheet1XmlStreamAsync(Token);
        await VerifyXml(sheet1Xml);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithReadOnlyMemoryOfCharValue(
        [CombinatorialMemberData(nameof(Strings))] string? value,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        CellModel cell = type switch
        {
            CellType.Cell => new Cell(value.AsMemory()),
            CellType.DataCell => new DataCell(value.AsMemory()),
            CellType.StyledCell => new StyledCell(value.AsMemory(), null),
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
        };

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value ?? "", sheet["A1"].StringValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithInvalidControlCharacterStringValue(CellType type, RowCollectionType rowType)
    {
        // Arrange
        const string value = "With\u0000Control\u0010\u001fCharacters";
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue(value));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal("WithControlCharacters", sheet["A1"].StringValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithStringValueThatLooksLikeEscapeSequence(CellType type, RowCollectionType rowType)
    {
        // Arrange
        const string value = "file_x0020_name.txt";
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue(value));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, false);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        Assert.Equal("file_x005F_x0020_name.txt", actualCell.InlineString?.Text?.Text);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithVeryLongStringValue(
        [CombinatorialValues(4095, 4096, 4097, 10000, 30000, 32767)] int length,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var value = new string('a', length);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue(value));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].StringValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithVeryLongStringValueContainingCharacterToEscape(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        var bufferSize = SpreadCheetahOptions.MinimumBufferSize;
        var options = new SpreadCheetahOptions { BufferSize = bufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var value = $"{new string('a', bufferSize)} & bbb";
        var cell = CellModel.Create(type, new CellValue(value));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].StringValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithVeryLongStringValueAndRowStyle(
        [CombinatorialValues(4095, 4096, 4097, 10000, 30000, 32767)] int length,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var value = new string('a', length);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue(value));
        var style = new Style { Font = { Italic = true } };
        var rowOptions = new RowOptions { DefaultStyle = style };

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].StringValue);
        Assert.True(sheet["A1"].Style.Font.Italic);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithVeryLongStringValueAndColumnStyle(
        [CombinatorialValues(4095, 4096, 4097, 10000, 30000, 32767)] int length,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var value = new string('a', length);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        var cell = CellModel.Create(type, new CellValue(value));
        var style = new Style { Font = { Italic = true } };
        var worksheetOptions = new WorksheetOptions();
        worksheetOptions.Column(1).DefaultStyle = style;
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].StringValue);
        Assert.True(sheet["A1"].Style.Font.Italic);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithIntegerValue(
        [CombinatorialValues(1234, 0, -1234, int.MinValue, int.MaxValue, null)] int? value,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<int>(value));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(value, sheet["A1"].IntValue);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellsWithLongValues(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        long?[] values =
        [
            0L,
            1234L,
            -1234L,
            314748364700000L,
            1000000000000001L,
            -1000000000000001L,
            9999999999999999L,
            -9999999999999999L,
            10000000000000000L,
            -10000000000000000L,
            11111111111111111L,
            -11111111111111111L,
            15555500000000000L,
            -15555500000000000L,
            999999999999999999L,
            -999999999999999999L,
            long.MinValue,
            long.MaxValue,
            null
        ];

        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, null, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        // Act
        foreach (var value in values)
        {
            var cellValue = new CellValue(new NullableValue<long>(value));
            var cell = CellModel.Create(type, cellValue);
            await spreadsheet.AddRowAsync(cell, rowType);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var zip = await ZipArchive.CreateAsync(stream, Token);
        using var sheet1Xml = await zip.GetSheet1XmlStreamAsync(Token);
        var settings = new VerifySettings();
        settings.IgnoreParameters(nameof(type), nameof(rowType));
        settings.UniqueForTargetFramework();
        await VerifyXml(sheet1Xml, settings);
    }

    private static IReadOnlyList<(float?, string)> FloatsWithExpectedStrings =>
    [
        (1234f, "1234"),
        (0.1f, "0.1"),
        (0.0f, "0"),
        (-0.1f, "-0.1"),
        (0.1111111f, "0.1111111"),
        (11.11111f, "11.11111"),
        (2.222222E+38f, "2.222222E+38"),
        (-0.3333333f, "-0.3333333"),
        (null, "")
    ];

    public static IEnumerable<int> FloatIndexes => Enumerable.Range(0, FloatsWithExpectedStrings.Count);

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithFloatValue(
        [CombinatorialMemberData(nameof(FloatIndexes))] int memberDataIndex,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var (initialValue, expectedValue) = FloatsWithExpectedStrings[memberDataIndex];
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<float>(initialValue));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        Assert.Equal(OpenXmlCellValue.Number, actualCell.GetDataType());
        Assert.Equal(expectedValue, actualCell.InnerText);
    }

    private static IReadOnlyList<(double? Initial, string Expected)> DoublesWithExpectedStrings =>
    [
        (1234d, "1234"),
        (0.1, "0.1"),
        (0.0, "0"),
        (-0.1, "-0.1"),
        (0.1111111111111, "0.1111111111111"),
        (11.1111111111111, "11.1111111111111"),
#if NET472_OR_GREATER
        (11.11111111111111111111, "11.1111111111111"),
#else
        (11.11111111111111111111, "11.11111111111111"),
#endif
        (2.2222222222E+50, "2.2222222222E+50"),
        (-0.3333333, "-0.3333333"),
        (null, "")
    ];

    public static IEnumerable<int> DoubleIndexes => Enumerable.Range(0, DoublesWithExpectedStrings.Count);

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithDoubleValue(
        [CombinatorialMemberData(nameof(DoubleIndexes))] int memberDataIndex,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var (initialValue, expectedValue) = DoublesWithExpectedStrings[memberDataIndex];
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<double>(initialValue));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        Assert.Equal(OpenXmlCellValue.Number, actualCell.GetDataType());
        Assert.Equal(expectedValue, actualCell.InnerText);
    }

    private static IReadOnlyList<(decimal?, string)> DecimalsWithExpectedStrings =>
    [
        (1234m, "1234"),
        (0.1m, "0.1"),
        (0.0m, "0"),
        (-0.1m, "-0.1"),
        (-0.3333333m, "-0.3333333"),
        (0.1111111111111m, "0.1111111111111"),
        (11.1111111111111m, "11.1111111111111"),
#if NET472_OR_GREATER
        (11.11111111111111111111m, "11.1111111111111"),
        (0.123456789012345678901234567m, "0.123456789012346"),
#else
        (11.11111111111111111111m, "11.11111111111111"),
        (0.123456789012345678901234567m, "0.12345678901234568"),
#endif
        (null, "")
    ];

    public static IEnumerable<int> DecimalIndexes => Enumerable.Range(0, DecimalsWithExpectedStrings.Count);

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithDecimalValue(
        [CombinatorialMemberData(nameof(DecimalIndexes))] int memberDataIndex,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var (initialValue, expectedValue) = DecimalsWithExpectedStrings[memberDataIndex];
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<decimal>(initialValue));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        Assert.Equal(OpenXmlCellValue.Number, actualCell.GetDataType());
        Assert.Equal(expectedValue, actualCell.InnerText);
    }

    public static IEnumerable<DateTime?> DateTimes() =>
    [
        new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Unspecified),
        new DateTime(2001, 2, 3, 4, 5, 6, DateTimeKind.Unspecified),
        new DateTime(2001, 2, 3, 4, 5, 6, 789, DateTimeKind.Unspecified),
        DateTime.MaxValue,
        DateTime.MinValue,
        null
    ];

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithDateTimeValue(
        [CombinatorialMemberData(nameof(DateTimes))] DateTime? value,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<DateTime>(value));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var workbook = new XLWorkbook(stream);
        var worksheet = workbook.Worksheets.Single();
        var actualCell = worksheet.Cell(1, 1);
        Assert.Equal(value?.ToOADate() ?? 0, actualCell.GetValue<double?>() ?? 0, 0.0001);
        Assert.Equal(NumberFormats.DateTimeSortable, actualCell.Style.NumberFormat.Format);
    }

#pragma warning disable CS0618 // Type or member is obsolete - Testing for backwards compatibilty
    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithDateTimeValueAndDefaultNumberFormat(
        [CombinatorialValues(NumberFormats.DateTimeSortable, NumberFormats.General, "mm-dd-yy", "yyyy", null)] string? defaultNumberFormat,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var value = new DateTime(2022, 9, 11, 14, 7, 13, DateTimeKind.Unspecified);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { DefaultDateTimeNumberFormat = defaultNumberFormat };
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<DateTime>(value));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        var expectedValue = DateTime.FromOADate(value.ToOADate());

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var workbook = new XLWorkbook(stream);
        var worksheet = workbook.Worksheets.Single();
        var actualCell = worksheet.Cell(1, 1);
        Assert.Equal(expectedValue.ToOADate(), actualCell.GetValue<double?>() ?? 0, 0.0001);
        var expectedNumberFormat = defaultNumberFormat ?? NumberFormats.General;
        var expectedStandardNumberFormatId = NumberFormatHelper.GetStandardNumberFormatId(expectedNumberFormat);
        if (expectedStandardNumberFormatId is { } formatId)
            Assert.Equal(formatId, actualCell.Style.NumberFormat.NumberFormatId);
        else
            Assert.Equal(expectedNumberFormat, actualCell.Style.NumberFormat.Format);
    }
#pragma warning restore CS0618 // Type or member is obsolete

    private static IReadOnlyList<(bool?, string)> BooleansWithExpectedStrings =>
    [
        (true, "1"),
        (false, "0"),
        (null, "")
    ];

    public static IEnumerable<int> BooleanIndexes => Enumerable.Range(0, BooleansWithExpectedStrings.Count);

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_CellWithBooleanValue(
        [CombinatorialMemberData(nameof(BooleanIndexes))] int memberDataIndex,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var (initialValue, expectedValue) = BooleansWithExpectedStrings[memberDataIndex];
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cellValue = new CellValue(new NullableValue<bool>(initialValue));
            var cell = CellModel.Create(type, cellValue);

            // Act
            await spreadsheet.AddRowAsync(cell, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = actual.WorkbookPart!.WorksheetParts.Single();
        var actualCell = sheetPart.Worksheet!.Descendants<OpenXmlCell>().Single();
        var expectedDataType = initialValue is null ? OpenXmlCellValue.Number : OpenXmlCellValue.Boolean;
        Assert.Equal(expectedDataType, actualCell.GetDataType());
        Assert.Equal(expectedValue, actualCell.InnerText);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleColumns(CellType type, RowCollectionType rowType)
    {
        // Arrange
        var values = Enumerable.Range(1, 1000).Select(x => x.ToString()).ToList();
        using var stream = new MemoryStream();
        await using (var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token))
        {
            await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
            var cells = values.ConvertAll(x => CellModel.Create(type, new CellValue(x)));

            // Act
            await spreadsheet.AddRowAsync(cells, rowType);
            await spreadsheet.FinishAsync(Token);
        }

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var workbook = new XLWorkbook(stream);
        var worksheet = workbook.Worksheets.Single();
        var actualValues = worksheet.Cells(true).Select(x => x.Value.GetText()).ToList();
        Assert.Equal(values, actualValues);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleColumnsWithVeryLongStringValues(CellType type, RowCollectionType rowType)
    {
        // Arrange
        var values = Enumerable.Range(1, 1000).Select(x => new string((char)('A' + (x % 26)), 1000)).ToList();
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cells = values.ConvertAll(x => CellModel.Create(type, new CellValue(x)));

        // Act
        await spreadsheet.AddRowAsync(cells, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var workbook = new XLWorkbook(stream);
        var worksheet = workbook.Worksheets.Single();
        var actualValues = worksheet.Cells(true).Select(x => x.Value.GetText()).ToList();
        Assert.Equal(values, actualValues);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleRows(CellType type, RowCollectionType rowType, bool withEmptyRowOptions)
    {
        // Arrange
        var values = Enumerable.Range(1, 1000).Select(x => x.ToString()).ToList();
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        RowOptions? rowOptions = withEmptyRowOptions ? new() : null;

        // Act
        foreach (var value in values)
        {
            var cell = CellModel.Create(type, new CellValue(value));
            await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualValues = sheet.Column("A").Cells.Select(x => x.StringValue);
        Assert.Equal(values, actualValues);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleRowsWithCharactersToEscape(CellType type, RowCollectionType rowType)
    {
        // Arrange
        const string cellValue = "'This \" text & has & &&&&&&' characters < that > needs & to & be & escaped!'";
        var values = Enumerable.Repeat(cellValue, 1000);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        // Act
        foreach (var value in values)
        {
            var cell = CellModel.Create(type, new CellValue(value));
            await spreadsheet.AddRowAsync(cell, rowType);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var workbook = new XLWorkbook(stream);
        var worksheet = workbook.Worksheets.Single();
        var actualValues = worksheet.Cells(true).Select(x => x.Value.GetText());
        Assert.All(actualValues, x => Assert.Equal(cellValue, x));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ExplicitCellReferences(
        CellValueType valueType,
        bool isNull,
        CellType cellType,
        RowCollectionType rowType,
        bool withColumnStyle,
        bool withRowStyle)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { DefaultDateTimeFormat = null, WriteCellReferenceAttributes = true };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);

        var cellValue = CellValue.Create(valueType, isNull);
        var cell = CellModel.Create(cellType, cellValue);
        var row1 = Enumerable.Repeat(cell, 10).ToList();
        var row2 = Enumerable.Repeat(cell, 1).ToList();
        var row3 = Enumerable.Repeat(cell, 100).ToList();

        var expectedRow1Refs = CellReferenceFactory.RowReferences(1, 10);
        var expectedRow2Refs = CellReferenceFactory.RowReferences(2, 1);
        var expectedRow3Refs = CellReferenceFactory.RowReferences(3, 100);

        var style = new Style { Font = { Italic = true } };
        var rowOptions = withRowStyle ? new RowOptions { DefaultStyle = style } : null;

        var worksheetOptions = new WorksheetOptions();
        if (withColumnStyle)
            worksheetOptions.Column(2).DefaultStyle = style;

        // Act
        await spreadsheet.StartWorksheetAsync("Sheet 1", worksheetOptions, Token);
        await spreadsheet.AddRowAsync(row1, rowType, rowOptions);
        await spreadsheet.AddRowAsync(row2, rowType, rowOptions);
        await spreadsheet.AddRowAsync(row3, rowType, rowOptions);

        await spreadsheet.StartWorksheetAsync("Sheet 2", worksheetOptions, Token);
        await spreadsheet.AddRowAsync(row1, rowType, rowOptions);

        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetParts = actual.WorkbookPart!.WorksheetParts.ToList();
        Assert.Equal(2, sheetParts.Count);

        var sheet1Rows = sheetParts[0].Worksheet!.Descendants<Row>().ToList();
        Assert.Equal(3, sheet1Rows.Count);

        var actualRow1Refs = sheet1Rows[0].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        var actualRow2Refs = sheet1Rows[1].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        var actualRow3Refs = sheet1Rows[2].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);

        Assert.Equal(expectedRow1Refs, actualRow1Refs);
        Assert.Equal(expectedRow2Refs, actualRow2Refs);
        Assert.Equal(expectedRow3Refs, actualRow3Refs);

        var sheet2Row = sheetParts[1].Worksheet!.Descendants<Row>().Single();
        var actualSheet2Refs = sheet2Row.Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        Assert.Equal(expectedRow1Refs, actualSheet2Refs);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ExplicitCellReferencesForLongStringValueCells(CellType cellType, RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize, WriteCellReferenceAttributes = true };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        var value = new string('a', options.BufferSize * 2);

        var cell = CellModel.Create(cellType, new CellValue(value));
        var row1 = Enumerable.Repeat(cell, 10).ToList();
        var row2 = Enumerable.Repeat(cell, 1).ToList();
        var row3 = Enumerable.Repeat(cell, 100).ToList();

        var expectedRow1Refs = CellReferenceFactory.RowReferences(1, 10);
        var expectedRow2Refs = CellReferenceFactory.RowReferences(2, 1);
        var expectedRow3Refs = CellReferenceFactory.RowReferences(3, 100);

        // Act
        await spreadsheet.StartWorksheetAsync("Sheet 1", token: Token);
        await spreadsheet.AddRowAsync(row1, rowType);
        await spreadsheet.AddRowAsync(row2, rowType);
        await spreadsheet.AddRowAsync(row3, rowType);

        await spreadsheet.StartWorksheetAsync("Sheet 2", token: Token);
        await spreadsheet.AddRowAsync(row1, rowType);

        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetParts = actual.WorkbookPart!.WorksheetParts.ToList();
        Assert.Equal(2, sheetParts.Count);

        var sheet1Rows = sheetParts[0].Worksheet!.Descendants<Row>().ToList();
        Assert.Equal(3, sheet1Rows.Count);

        var actualRow1Refs = sheet1Rows[0].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        var actualRow2Refs = sheet1Rows[1].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        var actualRow3Refs = sheet1Rows[2].Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);

        Assert.Equal(expectedRow1Refs, actualRow1Refs);
        Assert.Equal(expectedRow2Refs, actualRow2Refs);
        Assert.Equal(expectedRow3Refs, actualRow3Refs);

        var sheet2Row = sheetParts[1].Worksheet!.Descendants<Row>().Single();
        var actualSheet2Refs = sheet2Row.Descendants<OpenXmlCell>().Select(x => x.CellReference?.Value);
        Assert.Equal(expectedRow1Refs, actualSheet2Refs);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ExplicitCellReferenceForDateTimeCellWithDefaultStyling(
        bool isNull,
        bool withColumnStyle,
        bool withRowStyle)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { WriteCellReferenceAttributes = true };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);

        DateTime? cellValue = isNull ? null : new DateTime(2019, 8, 7, 6, 5, 4, DateTimeKind.Utc);
        var cell = new Cell(cellValue);

        var style = new Style { Font = { Italic = true } };
        var rowOptions = withRowStyle ? new RowOptions { DefaultStyle = style } : null;

        var worksheetOptions = new WorksheetOptions();
        if (withColumnStyle)
            worksheetOptions.Column(1).DefaultStyle = style;

        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);

        // Act
        await spreadsheet.AddRowAsync([cell], rowOptions, Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var actual = SpreadsheetDocument.Open(stream, true);
        var sheetPart = Assert.Single(actual.WorkbookPart!.WorksheetParts);
        var actualRow = Assert.Single(sheetPart.Worksheet!.Descendants<Row>());
        var actualCell = Assert.Single(actualRow.Descendants<OpenXmlCell>());
        Assert.Equal("A1", actualCell.CellReference?.Value);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowHeight(
        [CombinatorialValues(0.1, 10d, 123.456, 409d, null)] double? height,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var rowOptions = new RowOptions { Height = height };
        var expectedHeight = height ?? 15;

        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualHeight = sheet.Row(1).Height;
        Assert.Equal(expectedHeight, actualHeight, 5);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowOutlineLevelWithoutMaxRowOutlineLevel(
        [CombinatorialValues(0, 1, 3, 7)] int outlineLevel,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var rowOptions = new RowOptions { OutlineLevel = outlineLevel };

        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualOutlineLevel = sheet.Row(1).OutlineLevel;
        Assert.Equal(outlineLevel, actualOutlineLevel);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowOutlineLevelWithMaxRowOutlineLevel(
        [CombinatorialValues(0, 1, 3, 7)] int maxRowOutlineLevel,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        var worksheetOptions = new WorksheetOptions { MaxRowOutlineLevel = maxRowOutlineLevel };
        var rowOptions = new RowOptions { OutlineLevel = maxRowOutlineLevel };

        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        SpreadsheetAssert.Valid(stream);
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(maxRowOutlineLevel, sheet.Row(1).OutlineLevel);
        Assert.Equal(maxRowOutlineLevel, sheet.MaxRowOutlineLevel);
    }

    [Theory]
    [InlineData(2, 3)]
    [InlineData(5, 7)]
    public async Task Spreadsheet_AddRow_RowOutlineLevelGreaterThanMaxRowOutlineLevel(int maxRowOutlineLevel, int rowOutlineLevel)
    {
        // Arrange
        var worksheetOptions = new WorksheetOptions { MaxRowOutlineLevel = maxRowOutlineLevel };
        var rowOptions = new RowOptions { OutlineLevel = rowOutlineLevel };

        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, token: Token);

        // Act
        var exception = await Record.ExceptionAsync(async () =>
            await spreadsheet.AddRowAsync([new DataCell("value")], rowOptions, Token));

        // Assert
        var concreteException = Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("outline level", concreteException.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(rowOutlineLevel.ToString(), concreteException.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(maxRowOutlineLevel.ToString(), concreteException.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowHidden(
        [CombinatorialValues(true, false, null)] bool? hidden,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        var rowOptions = new RowOptions { Hidden = hidden };
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(hidden ?? false, sheet.Row(1).Hidden);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowCollapsed(
        [CombinatorialValues(true, false, null)] bool? collapsed,
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        var rowOptions = new RowOptions { Collapsed = collapsed };
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(collapsed ?? false, sheet.Row(1).Collapsed);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowStyle(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var rowOptions = new RowOptions { DefaultStyle = style };
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualRowStyle = sheet.Row(1).Style;
        var actualCellStyle = sheet["A1"].Style;
        Assert.Equal(fontColor, actualRowStyle.Font.Color);
        Assert.Equal(fontColor, actualCellStyle.Font.Color);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ColumnStyle(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var worksheetOptions = new WorksheetOptions();
        worksheetOptions.Column(1).DefaultStyle = style;
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualColumnStyle = sheet.Column("A").Style;
        var actualCellStyle = sheet["A1"].Style;
        Assert.Equal(fontColor, actualColumnStyle.Font.Color);
        Assert.Equal(fontColor, actualCellStyle.Font.Color);
    }

    [Fact]
    public async Task Spreadsheet_AddRow_ColumnStyleAndDefaultWidth()
    {
        // Arrange
        const double width = 23;
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, cancellationToken: Token);
        var style = new Style { Alignment = { WrapText = true } };
        var worksheetOptions = new WorksheetOptions { DefaultColumnWidth = width };
        worksheetOptions.Column(1).DefaultStyle = style;
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);

        // Act
        await spreadsheet.AddRowAsync([new("My value")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualColumnStyle = sheet.Column("A").Style;
        var actualCellStyle = sheet["A1"].Style;
        Assert.True(actualColumnStyle.Alignment.WrapText);
        Assert.True(actualCellStyle.Alignment.WrapText);
        Assert.Equal(width, sheet.Column("A").Width, 2);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowStyleForMultipleCells(IListType listType)
    {
        // Arrange
        const int cellCount = 10000;
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var rowOptions = new RowOptions { DefaultStyle = style };
        var cells = Enumerable.Range(1, cellCount).Select(x => new DataCell(x)).ToIList(listType);

        // Act
        await spreadsheet.AddRowAsync(cells, rowOptions, Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualRow = sheet.Row(1);
        var actualCells = actualRow.Cells.ToList();
        Assert.Equal(cellCount, actualCells.Count);
        Assert.All(actualCells, cell => Assert.Equal(fontColor, cell.Style.Font.Color));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_RowStyleForMultipleRows(bool withCustomHeight)
    {
        // Arrange
        const int rowCount = 10000;
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var style = new Style { Font = { Italic = true } };
        var random = new Random(42);
        var rowOptions = new RowOptions
        {
            DefaultStyle = style,
            Height = withCustomHeight ? random.NextDouble() : null
        };

        // Act
        for (var i = 0; i < rowCount; i++)
        {
            await spreadsheet.AddRowAsync([new(1)], rowOptions, Token);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualRows = Enumerable.Range(1, rowCount).Select(sheet.Row).ToList();
        Assert.All(actualRows, row => Assert.True(row.Style.Font.Italic));
        Assert.All(actualRows, row => Assert.True(row.Cells.First().Style.Font.Italic));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ColumnStyleForMultipleRows(IListType listType)
    {
        // Arrange
        const int rowCount = 10000;
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var worksheetOptions = new WorksheetOptions();
        worksheetOptions.Column(2).DefaultStyle = style;
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);
        var cells = new DataCell[] { new(1), new(2), new(3) }.ToIList(listType);

        // Act
        for (var i = 0; i < rowCount; i++)
        {
            await spreadsheet.AddRowAsync(cells, Token);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualCells = sheet.Column("B").Cells.ToList();
        Assert.Equal(rowCount, actualCells.Count);
        Assert.All(actualCells, cell => Assert.Equal(fontColor, cell.Style.Font.Color));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_ColumnStyleForMultipleColumns(bool withCustomWidth)
    {
        // Arrange
        const int columnCount = 10000;
        var random = new Random(42);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        var style = new Style { Font = { Italic = true } };
        var worksheetOptions = new WorksheetOptions();
        for (var i = 1; i <= columnCount; i++)
        {
            worksheetOptions.Column(i).DefaultStyle = style;
            if (withCustomWidth)
                worksheetOptions.Column(i).Width = random.NextDouble();
        }

        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);
        var cells = Enumerable.Range(1, columnCount).Select(x => new DataCell(x)).ToList();

        // Act
        await spreadsheet.AddRowAsync(cells, Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualColumns = Enumerable.Range(1, columnCount).Select(SpreadsheetUtility.GetColumnName).Select(sheet.Column).ToList();
        Assert.All(actualColumns, column => Assert.True(column.Style.Font.Italic));
        Assert.All(actualColumns, column => Assert.True(column.Cells.First().Style.Font.Italic));
    }

    [Fact]
    public async Task Spreadsheet_AddRow_RowStyleOnlyForOneRow()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var style = new Style { Font = { Italic = true } };
        var rowOptions = new RowOptions { DefaultStyle = style };

        // Act
        await spreadsheet.AddRowAsync([new(1)], Token);
        await spreadsheet.AddRowAsync([new(2)], rowOptions, Token);
        await spreadsheet.AddRowAsync([new(3)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var rows = Enumerable.Range(1, 3).Select(sheet.Row).ToList();
        Assert.Equal([false, true, false], rows.Select(r => r.Style.Font.Italic));
        Assert.Equal([false, true, false], rows.Select(r => r.Cells.First().Style.Font.Italic));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleRowOptions(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        const double height = 20.0;
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var rowOptions = new RowOptions { DefaultStyle = style, Height = height };
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType, rowOptions);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualRow = sheet.Row(1);
        var actualCellStyle = sheet["A1"].Style;
        Assert.Equal(fontColor, actualRow.Style.Font.Color);
        Assert.Equal(fontColor, actualCellStyle.Font.Color);
        Assert.Equal(height, actualRow.Height, 5);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_AddRow_MultipleColumnOptions(
        CellType type,
        RowCollectionType rowType)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        const double width = 20.0;
        var fontColor = System.Drawing.Color.FromArgb(255, 255, 69);
        var style = new Style { Font = { Color = fontColor } };
        var worksheetOptions = new WorksheetOptions();
        worksheetOptions.Column(1).DefaultStyle = style;
        worksheetOptions.Column(1).Hidden = true;
        worksheetOptions.Column(1).Width = width;
        await spreadsheet.StartWorksheetAsync("Sheet", worksheetOptions, Token);
        var cell = CellModel.Create(type, new CellValue("My value"));

        // Act
        await spreadsheet.AddRowAsync(cell, rowType);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualColumn = sheet.Column("A");
        var actualCellStyle = sheet["A1"].Style;
        Assert.Equal(fontColor, actualColumn.Style.Font.Color);
        Assert.Equal(fontColor, actualCellStyle.Font.Color);
        Assert.Equal(width, actualColumn.Width, 4);
    }
}
