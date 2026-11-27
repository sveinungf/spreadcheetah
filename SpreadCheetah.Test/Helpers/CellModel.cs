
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
}
