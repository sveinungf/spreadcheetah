using ClosedXML.Excel;
using SpreadCheetah.TestHelpers.Interfaces;

namespace SpreadCheetah.TestHelpers.Implementations;

internal sealed class ClosedXmlWorksheetCell(IXLCell cell) : IWorksheetCell
{
    public int? IntValue => cell.GetValue<int?>();

    public decimal? DecimalValue => cell.GetValue<decimal?>();

    public double? DoubleValue => cell.GetValue<double?>();

    public string? StringValue => cell.Value.IsBlank ? null : cell.GetText();

    public DateTime? DateTimeValue => cell.TryGetValue<double>(out var value) ? DateTime.FromOADate(value) : null;

    public IWorksheetCellValue Value => new ClosedXmlWorksheetCellValue(cell.Value);

    public IStyle Style => ClosedXmlStyle.Create(cell.Style);

    public string? Formula => cell.FormulaA1;

    public IWorksheetCellValue? CachedFormulaValue => cell.HasFormula
        ? new ClosedXmlWorksheetCellValue(cell.CachedValue)
        : null;
}
