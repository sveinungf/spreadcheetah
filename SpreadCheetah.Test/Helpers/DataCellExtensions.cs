namespace SpreadCheetah.Test.Helpers;

internal static class DataCellExtensions
{
    extension(DataCell dataCell)
    {
        public CellModel ToCellModel(CellType type) => type switch
        {
            CellType.Cell => new Cell(dataCell),
            CellType.DataCell => dataCell,
            CellType.StyledCell => new StyledCell(dataCell, null),
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
        };
    }
}
