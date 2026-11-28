namespace SpreadCheetah.Test.Helpers;

internal readonly union CellValue(
    string?,
    int,
    int?,
    long,
    long?,
    float,
    float?,
    double,
    double?,
    decimal,
    decimal?,
    bool,
    bool?,
    DateTime,
    DateTime?)
{
    public static CellValue Create(CellValueType valueType, bool isNull) => valueType switch
    {
        CellValueType.BoolFalse when isNull => new CellValue(null as bool?),
        CellValueType.BoolFalse => new CellValue(false),
        CellValueType.BoolTrue when isNull => new CellValue(null as bool?),
        CellValueType.BoolTrue => new CellValue(true),
        CellValueType.DateTime when isNull => new CellValue(null as DateTime?),
        CellValueType.DateTime => new CellValue(new DateTime(2021, 2, 3, 0, 0, 0, DateTimeKind.Unspecified)),
        CellValueType.Decimal when isNull => new CellValue(null as decimal?),
        CellValueType.Decimal => new CellValue(9.8m),
        CellValueType.Double when isNull => new CellValue(null as double?),
        CellValueType.Double => new CellValue(8.7),
        CellValueType.Float when isNull => new CellValue(null as float?),
        CellValueType.Float => new CellValue(7.6f),
        CellValueType.Int when isNull => new CellValue(null as int?),
        CellValueType.Int => new CellValue(12),
        CellValueType.Long when isNull => new CellValue(null as long?),
        CellValueType.Long => new CellValue(23L),
        CellValueType.String when isNull => new CellValue(null as string),
        CellValueType.String => new CellValue("abc"),
        _ => throw new ArgumentOutOfRangeException(nameof(valueType), valueType, null)
    };
}
