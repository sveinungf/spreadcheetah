using SpreadCheetah.Styling;

namespace SpreadCheetah.Test.Helpers;

internal static class CellFactory
{
    public static Cell Create(Formula formula, CellValueType valueType, CellValue value, StyleId? styleId = null) => value switch
    {
        string s => new Cell(formula, s, styleId),
        int i => new Cell(formula, i, styleId),
        long l => new Cell(formula, l, styleId),
        float f => new Cell(formula, f, styleId),
        double d => new Cell(formula, d, styleId),
        decimal m => new Cell(formula, m, styleId),
        bool b => new Cell(formula, b, styleId),
        DateTime dt => new Cell(formula, dt, styleId),
        null => valueType switch
        {
            CellValueType.BoolFalse => new Cell(formula, null as bool?, styleId),
            CellValueType.BoolTrue => new Cell(formula, null as bool?, styleId),
            CellValueType.DateTime => new Cell(formula, null as DateTime?, styleId),
            CellValueType.Decimal => new Cell(formula, null as decimal?, styleId),
            CellValueType.Double => new Cell(formula, null as double?, styleId),
            CellValueType.Float => new Cell(formula, null as float?, styleId),
            CellValueType.Int => new Cell(formula, null as int?, styleId),
            CellValueType.Long => new Cell(formula, null as long?, styleId),
            CellValueType.String => new Cell(formula, null as string, styleId),
            _ => throw new ArgumentOutOfRangeException(nameof(valueType), valueType, null)
        }
    };
}
