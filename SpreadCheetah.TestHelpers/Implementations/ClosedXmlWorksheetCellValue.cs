using ClosedXML.Excel;
using SpreadCheetah.TestHelpers.Extensions;
using SpreadCheetah.TestHelpers.Interfaces;

namespace SpreadCheetah.TestHelpers.Implementations;

internal sealed class ClosedXmlWorksheetCellValue(XLCellValue value)
    : IWorksheetCellValue
{
    public bool IsNull => value.IsBlank;
    public bool? BoolValue => IsNull ? null : value.GetBoolean();
    public int? IntValue => IsNull ? null : GetIntValue();
    public long? LongValue => IsNull ? null : GetLongValue();
    public float? FloatValue => IsNull ? null : (float)value.GetNumber();
    public double? DoubleValue => IsNull ? null : value.GetNumber();
    public DateTime? DateTimeValue => IsNull ? null : DateTime.FromOADate(value.GetUnifiedNumber());
    public string? StringValue => IsNull ? null : value.GetText();

    private int GetIntValue()
    {
        var longValue = GetLongValue();
        if (longValue is < int.MinValue or > int.MaxValue)
            throw new InvalidCastException($"Value '{value}' is not an integer");

        return (int)longValue;
    }

    private long GetLongValue()
    {
        var doubleValue = value.GetNumber();
        if (!double.IsInteger(doubleValue) || doubleValue is < long.MinValue or >= long.MaxValue)
            throw new InvalidCastException($"Value '{value}' is not an integer");

        return (long)doubleValue;
    }
}
