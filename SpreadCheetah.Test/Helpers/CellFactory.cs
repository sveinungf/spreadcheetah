using SpreadCheetah.Styling;

namespace SpreadCheetah.Test.Helpers;

internal static class CellFactory
{
    public static Cell Create(Formula formula, CellValue value, StyleId? styleId = null) => value switch
    {
        NullableValue<int> { Value: { } intValue } => new Cell(formula, intValue, styleId),
        NullableValue<int> => new Cell(formula, null as int?, styleId),
        NullableValue<long> { Value: { } longValue } => new Cell(formula, longValue, styleId),
        NullableValue<long> => new Cell(formula, null as long?, styleId),
        NullableValue<float> { Value: { } floatValue } => new Cell(formula, floatValue, styleId),
        NullableValue<float> => new Cell(formula, null as float?, styleId),
        NullableValue<double> { Value: { } doubleValue } => new Cell(formula, doubleValue, styleId),
        NullableValue<double> => new Cell(formula, null as double?, styleId),
        NullableValue<decimal> { Value: { } decimalValue } => new Cell(formula, decimalValue, styleId),
        NullableValue<decimal> => new Cell(formula, null as decimal?, styleId),
        NullableValue<bool> { Value: { } boolValue } => new Cell(formula, boolValue, styleId),
        NullableValue<bool> => new Cell(formula, null as bool?, styleId),
        NullableValue<DateTime> { Value: { } dateTimeValue } => new Cell(formula, dateTimeValue, styleId),
        NullableValue<DateTime> => new Cell(formula, null as DateTime?, styleId),
        string s => new Cell(formula, s, styleId),
        null => new Cell(formula, null as string, styleId)
    };
}
