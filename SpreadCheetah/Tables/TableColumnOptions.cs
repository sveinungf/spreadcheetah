using SpreadCheetah.Helpers;
using SpreadCheetah.Styling;

namespace SpreadCheetah.Tables;

/// <summary>
/// Provides column options for a table.
/// </summary>
public sealed class TableColumnOptions
{
    /// <summary>
    /// The total row label for the column.
    /// </summary>
    public string? TotalRowLabel
    {
        get;
        set
        {
            if (value is not null && !(TotalRowFormula is null && TotalRowFunction is null))
                TableThrowHelper.ColumnTotalRowNotMutuallyExclusive();

            field = value;
        }
    }

    /// <summary>
    /// The total row custom formula for the column.
    /// </summary>
    public Formula? TotalRowFormula
    {
        get;
        set
        {
            if (value is not null && !(TotalRowFunction is null && TotalRowLabel is null))
                TableThrowHelper.ColumnTotalRowNotMutuallyExclusive();

            field = value;
        }
    }

    /// <summary>
    /// The total row function for the column.
    /// </summary>
    public TableTotalRowFunction? TotalRowFunction
    {
        get;
        set
        {
            if (value is not null && !(TotalRowFormula is null && TotalRowLabel is null))
                TableThrowHelper.ColumnTotalRowNotMutuallyExclusive();

            field = Guard.DefinedEnumValue(value);
        }
    }

    /// <summary>
    /// The style to apply to the cell in the total row for the column.
    /// </summary>
    public Style? TotalRowStyle { get; set; }

    internal bool AffectsTotalRow => this is not
    {
        TotalRowFormula: null,
        TotalRowFunction: null,
        TotalRowLabel: null,
        TotalRowStyle: null
    };
}
