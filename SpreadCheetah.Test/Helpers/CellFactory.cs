using SpreadCheetah.Styling;

namespace SpreadCheetah.Test.Helpers;

internal static class CellFactory
{
    public static Cell Create(Formula formula, CellValueType valueType, bool isNull, StyleId? styleId, out object? value) => valueType switch
    {
        CellValueType.BoolFalse => CreateForBool(formula, isNull ? null : false, styleId, out value),
        CellValueType.BoolTrue => CreateForBool(formula, isNull ? null : true, styleId, out value),
        CellValueType.DateTime => CreateForDateTime(formula, isNull, styleId, out value),
        CellValueType.Decimal => CreateForDecimal(formula, isNull, styleId, out value),
        CellValueType.Double => CreateForDouble(formula, isNull, styleId, out value),
        CellValueType.Float => CreateForFloat(formula, isNull, styleId, out value),
        CellValueType.Int => CreateForInt(formula, isNull, styleId, out value),
        CellValueType.Long => CreateForLong(formula, isNull, styleId, out value),
        CellValueType.String => CreateForString(formula, isNull, styleId, out value),
        _ => throw new ArgumentOutOfRangeException(nameof(valueType), valueType, null)
    };

    private static Cell CreateForBool(Formula formula, bool? actualValue, StyleId? styleId, out object? value)
    {
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForDateTime(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        DateTime? actualValue = !isNull ? new DateTime(2021, 2, 3, 0, 0, 0, DateTimeKind.Unspecified) : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForDecimal(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        decimal? actualValue = !isNull ? 9.8m : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForDouble(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        double? actualValue = !isNull ? 8.7 : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForFloat(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        float? actualValue = !isNull ? 7.6f : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForInt(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        int? actualValue = !isNull ? 12 : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForLong(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        long? actualValue = !isNull ? 23L : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }

    private static Cell CreateForString(Formula formula, bool isNull, StyleId? styleId, out object? value)
    {
        var actualValue = !isNull ? "abc" : null;
        value = actualValue;
        return new Cell(formula, actualValue, styleId);
    }
}
