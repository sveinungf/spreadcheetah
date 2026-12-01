using ClosedXML.Excel;
using SpreadCheetah.TestHelpers.Interfaces;

namespace SpreadCheetah.TestHelpers.Implementations;

internal sealed class ClosedXmlWorksheetCell(IXLCell cell) : IWorksheetCell
{
    public int? IntValue => Value.IntValue;

    public decimal? DecimalValue => (decimal?)Value.DoubleValue;

    public double? DoubleValue => Value.DoubleValue;

    public string? StringValue => Value.StringValue;

    public DateTime? DateTimeValue => Value.DateTimeValue;

    public IWorksheetCellValue Value => new ClosedXmlWorksheetCellValue(cell.Value);

    public IStyle Style => ClosedXmlStyle.Create(cell.Style);

    public string? Formula => cell.FormulaA1;

    public IWorksheetCellValue? CachedFormulaValue => cell.HasFormula
        ? new ClosedXmlWorksheetCellValue(cell.CachedValue)
        : null;
}
