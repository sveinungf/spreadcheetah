
using SpreadCheetah.Styling;

namespace SpreadCheetah.Test.Helpers;

internal readonly union CellModel(DataCell, StyledCell, Cell)
{
    public static CellModel Create(CellType type, DataCell dataCell) => type switch
    {
        CellType.Cell => new Cell(dataCell),
        CellType.DataCell => dataCell,
        CellType.StyledCell => new StyledCell(dataCell, null),
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };

    public static CellModel Create(StyledCellType type, DataCell dataCell, StyleId? styleId) => type switch
    {
        StyledCellType.Cell => new Cell(dataCell, styleId),
        StyledCellType.StyledCell => new StyledCell(dataCell, styleId),
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };

    public static CellModel Create(StyledCellType type, CellValueType valueType, CellValue value, StyleId? styleId)
    {
        var dataCell = value switch
        {
            string s => new DataCell(s),
            int i => new DataCell(i),
            long l => new DataCell(l),
            float f => new DataCell(f),
            double d => new DataCell(d),
            decimal m => new DataCell(m),
            bool b => new DataCell(b),
            DateTime dt => new DataCell(dt),
            null => valueType switch
            {
                CellValueType.BoolFalse => new DataCell(null as bool?),
                CellValueType.BoolTrue => new DataCell(null as bool?),
                CellValueType.DateTime => new DataCell(null as DateTime?),
                CellValueType.Decimal => new DataCell(null as decimal?),
                CellValueType.Double => new DataCell(null as double?),
                CellValueType.Float => new DataCell(null as float?),
                CellValueType.Int => new DataCell(null as int?),
                CellValueType.Long => new DataCell(null as long?),
                CellValueType.String => new DataCell(null as string),
                _ => throw new ArgumentOutOfRangeException(nameof(valueType), valueType, null)
            }
        };

        return Create(type, dataCell, styleId);
    }
}
