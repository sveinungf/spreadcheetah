using ClosedXML.Excel;
using SpreadCheetah.TestHelpers.Extensions;
using SpreadCheetah.TestHelpers.Interfaces;
using System.Globalization;

namespace SpreadCheetah.TestHelpers.Implementations;

internal sealed class ClosedXmlWorksheetCellValue(XLCellValue value)
    : IWorksheetCellValue
{
    public bool IsNull => value.TryConvert(out Blank _);
    public bool? BoolValue => IsNull ? null : GetBoolValue();
    public int? IntValue => IsNull ? null : GetIntValue();
    public long? LongValue => IsNull ? null : GetLongValue();
    public float? FloatValue => IsNull ? null : (float)GetDoubleValue();
    public double? DoubleValue => IsNull ? null : GetDoubleValue();
    public DateTime? DateTimeValue => IsNull ? null : GetDateTimeValue();

    public string? StringValue
    {
        get
        {
            if (IsNull)
                return null;

            return value.ToString(CultureInfo.CurrentCulture);
        }
    }

    private bool GetBoolValue()
    {
        return value.TryConvert(out bool result)
            ? result
            : throw new InvalidCastException($"Value '{value}' is not a boolean");
    }

    private double GetDoubleValue()
    {
        return value.TryConvert(out double result, CultureInfo.CurrentCulture)
            ? result
            : throw new InvalidCastException($"Value '{value}' is not a number");
    }

    private int GetIntValue()
    {
        var longValue = GetLongValue();
        if (longValue is < int.MinValue or > int.MaxValue)
            throw new InvalidCastException($"Value '{value}' is not an integer");

        return (int)longValue;
    }

    private long GetLongValue()
    {
        var doubleValue = GetDoubleValue();
        if (!double.IsInteger(doubleValue) || doubleValue is < long.MinValue or > long.MaxValue)
            throw new InvalidCastException($"Value '{value}' is not an integer");

        return (long)doubleValue;
    }

    private DateTime GetDateTimeValue()
    {
        return value.TryConvert(out DateTime result)
            ? result
            : throw new InvalidCastException($"Value '{value}' is not a date/time");
    }
}
