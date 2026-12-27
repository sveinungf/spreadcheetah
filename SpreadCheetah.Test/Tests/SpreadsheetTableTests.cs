using SpreadCheetah.Styling;
using SpreadCheetah.Tables;
using SpreadCheetah.Test.Helpers;
using SpreadCheetah.Worksheets;
using System.Drawing;
using SpreadsheetAssert = SpreadCheetah.TestHelpers.SpreadsheetAssert;

namespace SpreadCheetah.Test.Tests;

public class SpreadsheetTableTests
{
    private static CancellationToken Token => TestContext.Current.CancellationToken;

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_Success(bool explicitlyFinishTable)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["Make", "Model", "Year"];

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(1975)], Token);

        if (explicitlyFinishTable)
            await spreadsheet.FinishTableAsync(Token);

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));
        Assert.Equal("Table1", actualTable.Name);
        Assert.Equal("TableStyleLight1", actualTable.TableStyle);
        Assert.Equal("A1:C3", actualTable.CellRangeReference);
        Assert.True(actualTable.ShowAutoFilter);
        Assert.True(actualTable.ShowHeaderRow);
        Assert.True(actualTable.BandedRows);
        Assert.False(actualTable.BandedColumns);
        Assert.False(actualTable.ShowTotalRow);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_TableStyle(TableStyle tableStyle)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(tableStyle);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model", "Year"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.FinishTableAsync(Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var expectedStyle = tableStyle is TableStyle.None ? "None" : $"TableStyle{tableStyle}";
        Assert.Equal(expectedStyle, actualTable.TableStyle);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_TotalRowFunction(TableTotalRowFunction function, bool explicitlyFinishTable)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        string[] headerNames = ["Make", "Model", "Price"];
        table.Column(1).TotalRowLabel = "Average price";
        table.Column(3).TotalRowFunction = function;

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(150000)], Token);

        if (explicitlyFinishTable)
            await spreadsheet.FinishTableAsync(Token);

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 3).Select(table.Column);
        Assert.Equal(headerNames, actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal([null, null, function], actualColumns.Select(x => x.TotalRowFunction));
        Assert.Equal("Table1", actualTable.Name);
        Assert.Equal("TableStyleLight19", actualTable.TableStyle);
        Assert.Equal("A1:C4", actualTable.CellRangeReference);
        Assert.Equal("Average price", sheet["A4"].StringValue);
        Assert.True(actualTable.ShowAutoFilter);
        Assert.True(actualTable.ShowHeaderRow);
        Assert.True(actualTable.ShowTotalRow);
        Assert.True(actualTable.BandedRows);
        Assert.False(actualTable.BandedColumns);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowFormula()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        const string formulaText = "NOW()";
        table.Column(1).TotalRowLabel = "Timestamp";
        table.Column(3).TotalRowFormula = new Formula(formulaText);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model", "Price"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(150000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal([null, null, formulaText], actualTable.Columns.Select(x => x.TotalRowFormula));
        Assert.Equal(formulaText, sheet["C4"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowR1C1Formula()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        table.Column(1).TotalRowLabel = "Reference value";
        table.Column(3).TotalRowFormula = Formula.R1C1("R[-1]C[-1]");
        const string expectedA1FormulaText = "B3";

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model", "Price"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(150000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal([null, null, expectedA1FormulaText], actualTable.Columns.Select(x => x.TotalRowFormula));
        Assert.Equal(expectedA1FormulaText, sheet["C4"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowR1C1FormulaInOffsetTable()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        table.Column(1).TotalRowLabel = "Reference value";
        table.Column(3).TotalRowFormula = Formula.R1C1("R[-1]C[-1]");
        const string expectedA1FormulaText = "D5";

        // Act
        await spreadsheet.AddRowAsync([], Token);
        await spreadsheet.AddRowAsync([], Token);
        spreadsheet.StartTable(table, firstColumnName: "C");
        await spreadsheet.AddHeaderRowAsync(["", "", "Make", "Model", "Price"], token: Token);
        await spreadsheet.AddRowAsync([new(), new(), new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new(), new(), new("Volkswagen"), new("Polo"), new(150000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal([null, null, expectedA1FormulaText], actualTable.Columns.Select(x => x.TotalRowFormula));
        Assert.Equal(expectedA1FormulaText, sheet["E6"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowStyle()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        var greenColor = Color.FromArgb(0, 255, 0);
        string[] headerNames = ["Make", "Model", "Price"];
        table.Column(2).TotalRowStyle = new Style { Fill = { Color = greenColor } };

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.True(actualTable.ShowTotalRow);
        Assert.Equal(greenColor, sheet["B3"].Style.Fill.Color);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowWithStyleAndLabelAndFunction()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        var redColor = Color.FromArgb(255, 0, 0);
        string[] headerNames = ["Make", "Model", "Price"];

        table.Column(1).TotalRowLabel = "Average price";
        table.Column(1).TotalRowStyle = new Style { Font = { Italic = true } };
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Average;
        table.Column(3).TotalRowStyle = new Style { Font = { Color = redColor } };

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(150000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.True(sheet["A4"].Style.Font.Italic);
        Assert.False(sheet["C4"].Style.Font.Italic);
        Assert.Equal(redColor, sheet["C4"].Style.Font.Color);
    }

    [Fact]
    public async Task Spreadsheet_Table_TotalRowFormulaWithStyle()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light19);
        var redColor = Color.FromArgb(255, 0, 0);
        const string formulaText = "NOW()";
        string[] headerNames = ["Make", "Model", "Price"];

        table.Column(1).TotalRowLabel = "Timestamp";
        table.Column(3).TotalRowFormula = new Formula(formulaText);
        table.Column(3).TotalRowStyle = new Style
        {
            Fill = { Color = redColor },
            Font = { Italic = true }
        };

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(150000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal([null, null, formulaText], actualTable.Columns.Select(x => x.TotalRowFormula));
        Assert.Equal(formulaText, sheet["C4"].Formula);
        Assert.Equal(redColor, sheet["C4"].Style.Fill.Color);
        Assert.True(sheet["C4"].Style.Font.Italic);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithoutRows(bool rowBefore, bool totalRow)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        if (rowBefore)
            await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);

        var table = new Table(TableStyle.Light1) { NumberOfColumns = 1 };

        if (totalRow)
            table.Column(1).TotalRowLabel = "Result";

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.FinishTableAsync(Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("no rows", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithoutColumns()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddRowAsync([new("Hello"), new("World!")], Token);
        var exception = await Record.ExceptionAsync(() => spreadsheet.FinishTableAsync(Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("no columns", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_EmptyHeaderRow(bool numberOfColumnsSet)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1)
        {
            NumberOfColumns = numberOfColumnsSet ? 3 : null
        };

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync([], token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table must have at least one header name.", exception.Message);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithOnlyHeaderRow(bool longHeaderRowValue)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = longHeaderRowValue
            ? ["Make", "Model", new string('\'', 28)] // Cause the empty row to be added asynchronously, due to buffer being full.
            : ["Make", "Model", "Year"];

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));
        Assert.Equal("A1:C2", actualTable.CellRangeReference);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithOnlyHeaderAndTotalRows()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["Make", "Model", "Year"];
        table.Column(1).TotalRowLabel = "Result";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Count;

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 3).Select(table.Column);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));
        Assert.Equal("A1:C3", actualTable.CellRangeReference);
        Assert.Equal("Result", sheet["A3"].StringValue);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithOnlyDataRow()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1) { NumberOfColumns = 3 };

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Sierra"), new(140000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(["Column1", "Column2", "Column3"], actualTable.Columns.Select(x => x.Name));
        Assert.Equal("A1:C2", actualTable.CellRangeReference);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithOnlyDataAndTotalRows(bool numberOfColumnsSet)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1)
        {
            NumberOfColumns = numberOfColumnsSet ? 5 : null
        };

        string[] expectedColumnNames = numberOfColumnsSet
            ? ["Column1", "Column2", "Column3", "Column4", "Column5"]
            : ["Column1", "Column2", "Column3"];

        var expectedCellRangeReference = numberOfColumnsSet
            ? "A1:E3"
            : "A1:C3";

        table.Column(1).TotalRowLabel = "Total";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Sum;

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(190000)], Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Sierra"), new(140000)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, actualColumns.Count).Select(table.Column);
        Assert.Equal(expectedColumnNames, actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));
        Assert.Equal(expectedCellRangeReference, actualTable.CellRangeReference);
        Assert.Equal("Total", sheet["A3"].StringValue);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithoutHeaderRowWithTotalRowFormula()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1) { NumberOfColumns = 2 };
        table.Column(2).TotalRowFormula = Formula.R1C1("R[-1]C[-1]");
        const string expectedFormulaText = "A2";

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddRowAsync([new(1), new(2)], Token);
        await spreadsheet.AddRowAsync([new(3), new(4)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(["Column1", "Column2"], actualTable.Columns.Select(x => x.Name));
        Assert.False(actualTable.ShowHeaderRow);
        Assert.True(actualTable.ShowTotalRow);
        Assert.Equal("A1:B3", actualTable.CellRangeReference);
        Assert.Equal([null, expectedFormulaText], actualTable.Columns.Select(x => x.TotalRowFormula));
        Assert.Equal(expectedFormulaText, sheet["B3"].Formula);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_StartingAtRow(
        [CombinatorialValues(2, 10, 999)] int startRow)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["Make", "Model", "Year"];

        for (var i = 1; i < startRow; i++)
        {
            await spreadsheet.AddRowAsync([new(i)], Token);
        }

        var expectedTableReference = $"A{startRow}:C{startRow + 2}";

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(1975)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(expectedTableReference, actualTable.CellRangeReference);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));

        var actualHeaderNames = sheet.Row(startRow).Cells.Select(x => x.StringValue);
        Assert.Equal(headerNames, actualHeaderNames);
        var firstColumnValues = sheet.Column("A").Cells.Skip(startRow).Take(2).Select(x => x.StringValue);
        Assert.Equal(["Ford", "Volkswagen"], firstColumnValues);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithTotalRowAndStartingAtRow(
        [CombinatorialValues(2, 10, 999)] int startRow)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["Make", "Model", "Year"];
        table.Column(1).TotalRowLabel = "Oldest";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Minimum;

        for (var i = 1; i < startRow; i++)
        {
            await spreadsheet.AddRowAsync([new(i)], Token);
        }

        var expectedTableReference = $"A{startRow}:C{startRow + 3}";

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([new("Volkswagen"), new("Polo"), new(1975)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 3).Select(table.Column);
        Assert.Equal(expectedTableReference, actualTable.CellRangeReference);
        Assert.Equal(headerNames, actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));

        var actualHeaderNames = sheet.Row(startRow).Cells.Select(x => x.StringValue);
        Assert.Equal(headerNames, actualHeaderNames);
        var firstColumnValues = sheet.Column("A").Cells.Skip(startRow).Take(3).Select(x => x.StringValue);
        Assert.Equal(["Ford", "Volkswagen", "Oldest"], firstColumnValues);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_StartingAtColumn(
        [CombinatorialValues("B", "K", "CB")] string startColumn)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        var columnNumber = ColumnName.Parse(startColumn);
        var firstHeaderCells = Enumerable.Repeat("", columnNumber - 1);
        var firstDataCells = Enumerable.Repeat(new DataCell(), columnNumber - 1);
        string[] headerNames = ["Make", "Model", "Year"];

        var endColumn = SpreadsheetUtility.GetColumnName(columnNumber + 2);
        var expectedTableReference = $"{startColumn}1:{endColumn}3";

        // Act
        spreadsheet.StartTable(table, startColumn);
        await spreadsheet.AddHeaderRowAsync([.. firstHeaderCells, .. headerNames], token: Token);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Volkswagen"), new("Polo"), new(1975)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(expectedTableReference, actualTable.CellRangeReference);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));

        var actualHeaderNames = sheet.Row(1).Cells.Select(x => x.StringValue);
        Assert.Equal(headerNames, actualHeaderNames);
        var firstColumnValues = sheet.Column(startColumn).Cells.Skip(1).Take(2).Select(x => x.StringValue);
        Assert.Equal(["Ford", "Volkswagen"], firstColumnValues);
        var prefixColumns = Enumerable.Range(1, columnNumber - 1).Select(i => sheet.Column(SpreadsheetUtility.GetColumnName(i)));
        Assert.All(prefixColumns, column => Assert.Empty(column.Cells));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithTotalRowAndStartingAtColumn(
        [CombinatorialValues("B", "K", "CB")] string startColumn)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        var columnNumber = ColumnName.Parse(startColumn);
        var firstHeaderCells = Enumerable.Repeat("", columnNumber - 1);
        var firstDataCells = Enumerable.Repeat(new DataCell(), columnNumber - 1);
        string[] headerNames = ["Make", "Model", "Year"];
        table.Column(1).TotalRowLabel = "Oldest";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Minimum;

        var endColumn = SpreadsheetUtility.GetColumnName(columnNumber + 2);
        var expectedTableReference = $"{startColumn}1:{endColumn}4";

        // Act
        spreadsheet.StartTable(table, startColumn);
        await spreadsheet.AddHeaderRowAsync([.. firstHeaderCells, .. headerNames], token: Token);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Volkswagen"), new("Polo"), new(1975)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 3).Select(table.Column);
        Assert.Equal(expectedTableReference, actualTable.CellRangeReference);
        Assert.Equal(headerNames, actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));

        var actualHeaderNames = sheet.Row(1).Cells.Select(x => x.StringValue);
        Assert.Equal(headerNames, actualHeaderNames);
        var firstColumnValues = sheet.Column(startColumn).Cells.Skip(1).Take(3).Select(x => x.StringValue);
        Assert.Equal(["Ford", "Volkswagen", "Oldest"], firstColumnValues);
        Assert.Equal("Oldest", sheet[startColumn, 4].StringValue);
        Assert.Equal("SUBTOTAL(105,[Year])", sheet[endColumn, 4].Formula);
        var prefixColumns = Enumerable.Range(1, columnNumber - 1).Select(i => sheet.Column(SpreadsheetUtility.GetColumnName(i)));
        Assert.All(prefixColumns, column => Assert.Empty(column.Cells));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_WithOnlyDataAndTotalRowsStartingAtColumn(
        [CombinatorialValues("B", "K", "CB")] string startColumn,
        bool numberOfColumnsSet)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1)
        {
            NumberOfColumns = numberOfColumnsSet ? 3 : null
        };
        var columnNumber = ColumnName.Parse(startColumn);
        var firstDataCells = Enumerable.Repeat(new DataCell(), columnNumber - 1);
        table.Column(1).TotalRowLabel = "Oldest";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Minimum;

        var endColumn = SpreadsheetUtility.GetColumnName(columnNumber + 2);
        var expectedTableReference = $"{startColumn}1:{endColumn}3";

        // Act
        spreadsheet.StartTable(table, startColumn);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.AddRowAsync([.. firstDataCells, new("Volkswagen"), new("Polo"), new(1975)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 3).Select(table.Column);
        Assert.Equal(expectedTableReference, actualTable.CellRangeReference);
        Assert.Equal(["Column1", "Column2", "Column3"], actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));
        Assert.Equal("Oldest", sheet[startColumn, 3].StringValue);
        Assert.Equal("SUBTOTAL(105,[Column3])", sheet[endColumn, 3].Formula);
        var prefixColumns = Enumerable.Range(1, columnNumber - 1).Select(i => sheet.Column(SpreadsheetUtility.GetColumnName(i)));
        Assert.All(prefixColumns, column => Assert.Empty(column.Cells));
    }

    [Fact]
    public async Task Spreadsheet_Table_TwoActiveTables()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        var table1 = new Table(TableStyle.Light1);
        var table2 = new Table(TableStyle.Light2);

        // Act
        spreadsheet.StartTable(table1);
        var exception = Record.Exception(() => spreadsheet.StartTable(table2));

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("active", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_FinishTableWithoutStartingIt()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);

        // Act
        await spreadsheet.AddHeaderRowAsync(["Make", "Model", "Year"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        var exception = await Record.ExceptionAsync(() => spreadsheet.FinishTableAsync(Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("active", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_FinishTableTwice()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model", "Year"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo"), new(1993)], Token);
        await spreadsheet.FinishTableAsync(Token);
        var exception = await Record.ExceptionAsync(() => spreadsheet.FinishTableAsync(Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("active", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_AddHeaderRowTwice()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames1 = ["Make", "Model", "Year"];
        string[] headerNames2 = ["Width", "Height", "Length"];

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames1, token: Token);
        await spreadsheet.AddHeaderRowAsync(headerNames2, token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(headerNames1, actualTable.Columns.Select(x => x.Name));
        Assert.Equal(headerNames1, sheet.Row(1).Cells.Select(x => x.StringValue));
        Assert.Equal(headerNames2, sheet.Row(2).Cells.Select(x => x.StringValue));
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_DuplicateHeaderNames(bool differentCasing)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames =
        [
            "TheMake",
            "Model",
            differentCasing ? "THEMAKE" : "TheMake"
        ];

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("TheMake", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowWithEmptyString()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["Make", "", "Model"];

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Contains("Header for table column 2 was null or empty.", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowLongerThanTableColumns()
    {
        // Arrange
        const int numberOfColumns = 3;
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1) { NumberOfColumns = numberOfColumns };
        string[] headerNames = ["A", "B", "C", "D", "E"];

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(headerNames.Take(numberOfColumns), actualTable.Columns.Select(x => x.Name));
        Assert.Equal(headerNames, sheet.Row(1).Cells.Select(x => x.StringValue));
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowShorterThanTableColumns()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1) { NumberOfColumns = 5 };
        string[] headerNames = ["A", "B", "C"];

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table was expected to have 5 header names, but only 3 were supplied.", exception.Message);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowShorterThanTableColumnsInOffsetTable()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1) { NumberOfColumns = 5 };
        string[] headerNames = ["A", "B", "C"];

        // Act
        spreadsheet.StartTable(table, firstColumnName: "C");
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table was expected to have 5 header names, but only 1 were supplied. Note that the current table starts at column 'C', while AddHeaderRowAsync always starts at column 'A'.", exception.Message);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowLongerThanTotalRow()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(1).TotalRowLabel = "Sum";
        table.Column(3).TotalRowFunction = TableTotalRowFunction.Sum;
        string[] headerNames = ["A", "B", "C", "D", "E"];

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumns = actualTable.Columns;
        var columns = Enumerable.Range(1, 5).Select(table.Column);
        Assert.Equal(headerNames, actualColumns.Select(x => x.Name));
        Assert.Equal(columns.Select(x => x.TotalRowLabel), actualColumns.Select(x => x.TotalRowLabel));
        Assert.Equal(columns.Select(x => x.TotalRowFunction), actualColumns.Select(x => x.TotalRowFunction));
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowShorterThanTotalRow()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(5).TotalRowFunction = TableTotalRowFunction.Sum;
        string[] headerNames = ["A", "B", "C"];

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table was expected to have 5 header names, but only 3 were supplied.", exception.Message);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowEndingBeforeTableStart()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        string[] headerNames = ["A", "B", "C"];

        // Act
        spreadsheet.StartTable(table, "D");
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync(headerNames, token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table must have at least one header name. Note that the current table starts at column 'D', while AddHeaderRowAsync always starts at column 'A'.", exception.Message);
    }

    [Fact]
    public async Task Spreadsheet_Table_EmptyHeaderRowInOffsetTable()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table, "D");
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync([], token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
        Assert.Equal("Table must have at least one header name. Note that the current table starts at column 'D', while AddHeaderRowAsync always starts at column 'A'.", exception.Message);
    }

    [Theory]
    [InlineData("R")]
    [InlineData("'")]
    [InlineData("\"")]
    [InlineData("A1")]
    [InlineData("R1C1")]
    [InlineData("Z$100")]
    [InlineData("\"With-Special!#¤%Characters\"")]
    [InlineData("With-Special<>&'\\Characters")]
    [InlineData("<>&'\\StartingWithSpecialCharacters")]
    [InlineData("With\"Quotation\"Marks")]
    [InlineData("WithNorwegianCharactersÆØÅ")]
    [InlineData("With\ud83d\udc4dEmoji")]
    [InlineData("With🌉Emoji")]
    [InlineData("🌉StartingWithEmoji")]
    [InlineData("With\tValid\u007fControlCharacters")]
    [InlineData("WithCharacters\u00a0\u00c9\u00ffBetween160And255")]
    public async Task Spreadsheet_Table_ValidHeaderName(string headerName)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync([headerName], token: Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal([headerName], actualTable.Columns.Select(x => x.Name));
        Assert.Equal([headerName], sheet.Row(1).Cells.Select(x => x.StringValue));
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    [InlineData("\t")]
    [InlineData(" Leading whitespace")]
    [InlineData("Trailing whitespace ")]
    public async Task Spreadsheet_Table_InvalidHeaderName(string headerName)
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table);
        var exception = await Record.ExceptionAsync(() => spreadsheet.AddHeaderRowAsync([headerName], token: Token).AsTask());

        // Assert
        Assert.IsType<SpreadCheetahException>(exception);
    }

    [Theory]
    [InlineData(100)]
    [InlineData(10000)]
    public async Task Spreadsheet_Table_WithManyColumns(int count)
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        var headerNames = Enumerable
            .Range(1, count)
            .Select(SpreadsheetUtility.GetColumnName)
            .ToList();

        var values = Enumerable.Range(1, count)
            .Select(x => new DataCell(x))
            .ToList();

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
        await spreadsheet.AddRowAsync(values, Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(headerNames, actualTable.Columns.Select(x => x.Name));
        Assert.Equal($"A1:{headerNames[^1]}2", actualTable.CellRangeReference);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_MultipleInWorksheet(
        [CombinatorialValues(2, 10, 100)] int count)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(2).TotalRowFunction = TableTotalRowFunction.Sum;
        string[] headerNames = ["Text", "Number"];

        // Act
        for (var i = 0; i < count; ++i)
        {
            spreadsheet.StartTable(table);
            await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
            await spreadsheet.AddRowAsync([new($"Number {i}"), new(i)], Token);
            await spreadsheet.FinishTableAsync(Token);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.Equal(count, sheet.Tables.Count);
        Assert.All(sheet.Tables, x => Assert.Equal(headerNames, x.Columns.Select(c => c.Name)));
        Assert.Distinct(sheet.Tables.Select(x => x.Name), StringComparer.OrdinalIgnoreCase);
    }

    [Theory, CombinatorialData]
    public async Task Spreadsheet_Table_MultipleWorksheetsWithTables(
        [CombinatorialValues(2, 10, 100)] int count)
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        var table = new Table(TableStyle.Light1);
        table.Column(2).TotalRowFunction = TableTotalRowFunction.Sum;
        string[] headerNames = ["Text", "Number"];

        // Act
        for (var i = 0; i < count; ++i)
        {
            await spreadsheet.StartWorksheetAsync($"Sheet {i}", token: Token);
            spreadsheet.StartTable(table);
            await spreadsheet.AddHeaderRowAsync(headerNames, token: Token);
            await spreadsheet.AddRowAsync([new($"Number {i}"), new(i)], Token);
            await spreadsheet.FinishTableAsync(Token);
        }

        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheets = SpreadsheetAssert.Sheets(stream);
        Assert.Equal(count, sheets.Count);
        Assert.All(sheets, x => Assert.Single(x.Tables));
        var allTables = sheets.SelectMany(x => x.Tables);
        Assert.Distinct(allTables.Select(x => x.Name), StringComparer.OrdinalIgnoreCase);
        Assert.All(allTables, x => Assert.Equal(headerNames, x.Columns.Select(c => c.Name)));
    }

    [Fact]
    public async Task Spreadsheet_Table_WithMaxLengthName()
    {
        // Arrange
        var name = new string('a', 255);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1, name);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        Assert.Equal(name, actualTable.Name);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithMaxLengthHeaderName()
    {
        // Arrange
        var headerName = new string('a', 255);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync([headerName], token: Token);
        await spreadsheet.AddRowAsync([new("Ford")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumn = Assert.Single(actualTable.Columns);
        Assert.Equal(headerName, actualColumn.Name);
        Assert.Equal(headerName, sheet["A1"].StringValue);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithLongTotalRowLabel()
    {
        // Arrange
        var totalRowLabel = new string('a', 4096);
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(1).TotalRowLabel = totalRowLabel;

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumn = Assert.Single(actualTable.Columns);
        Assert.Equal(totalRowLabel, actualColumn.TotalRowLabel);
        Assert.Equal(totalRowLabel, sheet["A3"].StringValue);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithLongTotalRowFormula()
    {
        // Arrange
        var formulaText = "CONCATENATE(A1," + new string('a', 4096) + ")";
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(1).TotalRowFormula = new Formula(formulaText);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumn = Assert.Single(actualTable.Columns);
        Assert.Equal(formulaText, actualColumn.TotalRowFormula);
        Assert.Equal(formulaText, sheet["A3"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithLongTotalRowR1C1Formula()
    {
        // Arrange
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(1).TotalRowFormula = Formula.R1C1("CONCATENATE(R[-2]C," + new string('a', 4096) + ")");
        var expectedFormulaText = "CONCATENATE(A1," + new string('a', 4096) + ")";

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumn = Assert.Single(actualTable.Columns);
        Assert.Equal(expectedFormulaText, actualColumn.TotalRowFormula);
        Assert.Equal(expectedFormulaText, sheet["A3"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_WithLongTotalRowFormulaContainingCharactersToEscape()
    {
        // Arrange
        var formulaText = "CONCATENATE(\"<&>\",\"" + new string('a', 1000) + "\",\"<&>\",\"" + new string('b', 1000) + "\",\"<&>\",\"" + new string('c', 1000) + "\")";
        using var stream = new MemoryStream();
        var options = new SpreadCheetahOptions { BufferSize = SpreadCheetahOptions.MinimumBufferSize };
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, options, Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);
        table.Column(1).TotalRowFormula = new Formula(formulaText);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        var actualTable = Assert.Single(sheet.Tables);
        var actualColumn = Assert.Single(actualTable.Columns);
        Assert.Equal(formulaText, actualColumn.TotalRowFormula);
        Assert.Equal(formulaText, sheet["A3"].Formula);
    }

    [Fact]
    public async Task Spreadsheet_Table_HeaderRowCellsWithStyle()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Medium10);
        var style = new Style
        {
            Fill = { Color = Color.Blue },
            Font = { Italic = true }
        };

        var styleId = spreadsheet.AddStyle(style);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model"], styleId, Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo")], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.All(sheet.Row(1).Cells, x => Assert.True(x.Style.Font.Italic));
    }

    [Fact]
    public async Task Spreadsheet_Table_DataRowCellsWithStyle()
    {
        // Arrange
        using var stream = new MemoryStream();
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(stream, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Medium10);
        var colorStyle = new Style { Fill = { Color = Color.Blue } };
        var italicStyle = new Style { Font = { Italic = true } };
        var colorStyleId = spreadsheet.AddStyle(colorStyle);
        var italicStyleId = spreadsheet.AddStyle(italicStyle);

        // Act
        spreadsheet.StartTable(table);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model"], token: Token);
        await spreadsheet.AddRowAsync([new StyledCell("Ford", colorStyleId), new("Mondeo", null)], Token);
        await spreadsheet.AddRowAsync([new StyledCell("Opel", null), new("Astra", italicStyleId)], Token);
        await spreadsheet.FinishAsync(Token);

        // Assert
        using var sheet = SpreadsheetAssert.SingleSheet(stream);
        Assert.True(sheet["B3"].Style.Font.Italic);
    }

    [Fact]
    public async Task Spreadsheet_Table_InvalidFirstColumnName()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table = new Table(TableStyle.Light1);

        // Act & Assert
        Assert.Throws<ArgumentException>(() => spreadsheet.StartTable(table, "1"));
    }

    [Fact]
    public async Task Spreadsheet_Table_DuplicateTableName()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        await spreadsheet.StartWorksheetAsync("Sheet", token: Token);
        var table1 = new Table(TableStyle.Light1, "Table");
        spreadsheet.StartTable(table1);
        await spreadsheet.AddHeaderRowAsync(["Make", "Model"], token: Token);
        await spreadsheet.AddRowAsync([new("Ford"), new("Mondeo")], Token);
        await spreadsheet.FinishTableAsync(Token);

        var table2 = new Table(TableStyle.Light2, "Table");

        // Act & Assert
        Assert.Throws<ArgumentException>(() => spreadsheet.StartTable(table2));
    }

    [Fact]
    public async Task Spreadsheet_Table_WorksheetWithAutoFilter()
    {
        // Arrange
        await using var spreadsheet = await Spreadsheet.CreateNewAsync(Stream.Null, cancellationToken: Token);
        var options = new WorksheetOptions { AutoFilter = new AutoFilterOptions("A1:A4") };
        await spreadsheet.StartWorksheetAsync("Sheet", options, Token);
        var table = new Table(TableStyle.Light1);

        // Act & Assert
        Assert.Throws<SpreadCheetahException>(() => spreadsheet.StartTable(table));
    }
}
