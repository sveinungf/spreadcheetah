using SpreadCheetah.Styling;

namespace SpreadCheetah.Test.Helpers;

internal readonly union CellModel(DataCell, StyledCell, Cell)
{
    public static CellModel Create(CellType type, CellValue value) => type switch
    {
        CellType.Cell => ToCell(value, null),
        CellType.DataCell => ToDataCell(value),
        CellType.StyledCell => ToStyledCell(value, null),
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };

    public static CellModel Create(StyledCellType type, CellValue value, StyleId? styleId) => type switch
    {
        StyledCellType.Cell => ToCell(value, styleId),
        StyledCellType.StyledCell => ToStyledCell(value, styleId),
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };

    private static DataCell ToDataCell(CellValue value) => value switch
    {
        NullableValue<int> { Value: { } intValue } => new DataCell(intValue),
        NullableValue<int> => new DataCell(null as int?),
        NullableValue<long> { Value: { } longValue } => new DataCell(longValue),
        NullableValue<long> => new DataCell(null as long?),
        NullableValue<float> { Value: { } floatValue } => new DataCell(floatValue),
        NullableValue<float> => new DataCell(null as float?),
        NullableValue<double> { Value: { } doubleValue } => new DataCell(doubleValue),
        NullableValue<double> => new DataCell(null as double?),
        NullableValue<decimal> { Value: { } decimalValue } => new DataCell(decimalValue),
        NullableValue<decimal> => new DataCell(null as decimal?),
        NullableValue<bool> { Value: { } boolValue } => new DataCell(boolValue),
        NullableValue<bool> => new DataCell(null as bool?),
        NullableValue<DateTime> { Value: { } dateTimeValue } => new DataCell(dateTimeValue),
        NullableValue<DateTime> => new DataCell(null as DateTime?),
        string s => new DataCell(s),
        null => new DataCell(null as string)
    };

    private static StyledCell ToStyledCell(CellValue value, StyleId? styleId) => value switch
    {
        NullableValue<int> { Value: { } intValue } => new StyledCell(intValue, styleId),
        NullableValue<int> => new StyledCell(null as int?, styleId),
        NullableValue<long> { Value: { } longValue } => new StyledCell(longValue, styleId),
        NullableValue<long> => new StyledCell(null as long?, styleId),
        NullableValue<float> { Value: { } floatValue } => new StyledCell(floatValue, styleId),
        NullableValue<float> => new StyledCell(null as float?, styleId),
        NullableValue<double> { Value: { } doubleValue } => new StyledCell(doubleValue, styleId),
        NullableValue<double> => new StyledCell(null as double?, styleId),
        NullableValue<decimal> { Value: { } decimalValue } => new StyledCell(decimalValue, styleId),
        NullableValue<decimal> => new StyledCell(null as decimal?, styleId),
        NullableValue<bool> { Value: { } boolValue } => new StyledCell(boolValue, styleId),
        NullableValue<bool> => new StyledCell(null as bool?, styleId),
        NullableValue<DateTime> { Value: { } dateTimeValue } => new StyledCell(dateTimeValue, styleId),
        NullableValue<DateTime> => new StyledCell(null as DateTime?, styleId),
        string s => new StyledCell(s, styleId),
        null => new StyledCell(null as string, styleId)
    };

    private static Cell ToCell(CellValue value, StyleId? styleId) => value switch
    {
        NullableValue<int> { Value: { } intValue } => new Cell(intValue, styleId),
        NullableValue<int> => new Cell(null as int?, styleId),
        NullableValue<long> { Value: { } longValue } => new Cell(longValue, styleId),
        NullableValue<long> => new Cell(null as long?, styleId),
        NullableValue<float> { Value: { } floatValue } => new Cell(floatValue, styleId),
        NullableValue<float> => new Cell(null as float?, styleId),
        NullableValue<double> { Value: { } doubleValue } => new Cell(doubleValue, styleId),
        NullableValue<double> => new Cell(null as double?, styleId),
        NullableValue<decimal> { Value: { } decimalValue } => new Cell(decimalValue, styleId),
        NullableValue<decimal> => new Cell(null as decimal?, styleId),
        NullableValue<bool> { Value: { } boolValue } => new Cell(boolValue, styleId),
        NullableValue<bool> => new Cell(null as bool?, styleId),
        NullableValue<DateTime> { Value: { } dateTimeValue } => new Cell(dateTimeValue, styleId),
        NullableValue<DateTime> => new Cell(null as DateTime?, styleId),
        string s => new Cell(s, styleId),
        null => new Cell(null as string, styleId)
    };
}
