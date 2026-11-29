namespace SpreadCheetah.Test.Helpers;

internal readonly union CellValue(
    string?,
    NullableValue<int>,
    NullableValue<long>,
    NullableValue<float>,
    NullableValue<double>,
    NullableValue<decimal>,
    NullableValue<bool>,
    NullableValue<DateTime>)
{
    public static CellValue Create(CellValueType valueType, bool isNull) => valueType switch
    {
        CellValueType.BoolFalse when isNull => new CellValue(CreateNullValue<bool>()),
        CellValueType.BoolFalse => new CellValue(CreateValue(false)),
        CellValueType.BoolTrue when isNull => new CellValue(CreateNullValue<bool>()),
        CellValueType.BoolTrue => new CellValue(CreateValue(true)),
        CellValueType.DateTime when isNull => new CellValue(CreateNullValue<DateTime>()),
        CellValueType.DateTime => new CellValue(CreateValue(new DateTime(2021, 2, 3, 0, 0, 0, DateTimeKind.Unspecified))),
        CellValueType.Decimal when isNull => new CellValue(CreateNullValue<decimal>()),
        CellValueType.Decimal => new CellValue(CreateValue(9.8m)),
        CellValueType.Double when isNull => new CellValue(CreateNullValue<double>()),
        CellValueType.Double => new CellValue(CreateValue(8.7)),
        CellValueType.Float when isNull => new CellValue(CreateNullValue<float>()),
        CellValueType.Float => new CellValue(CreateValue(7.6f)),
        CellValueType.Int when isNull => new CellValue(CreateNullValue<int>()),
        CellValueType.Int => new CellValue(CreateValue(12)),
        CellValueType.Long when isNull => new CellValue(CreateNullValue<long>()),
        CellValueType.Long => new CellValue(CreateValue(23L)),
        CellValueType.String when isNull => new CellValue(null),
        CellValueType.String => new CellValue("abc"),
        _ => throw new ArgumentOutOfRangeException(nameof(valueType), valueType, null)
    };

    private static NullableValue<T> CreateValue<T>(T value) where T : struct => new(value);
    private static NullableValue<T> CreateNullValue<T>() where T : struct => new(null);

    public DataCell ToDataCell() => this switch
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
}
