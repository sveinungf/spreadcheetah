using SpreadCheetah.Styling;
using SpreadCheetah.Styling.Internal;

namespace SpreadCheetah.Tables.Internal;

internal readonly record struct ImmutableTableColumnOptions
{
    public required string? TotalRowLabel { get; init; }
    public required Formula? TotalRowFormula { get; init; }
    public required TableTotalRowFunction? TotalRowFunction { get; init; }
    public required StyleId? TotalRowStyleId { get; init; }

    public static ImmutableTableColumnOptions From(TableColumnOptions options, StyleManager styleManager)
    {
        var totalRowStyleId = options.TotalRowStyle is { } style
            ? styleManager.AddStyleIfNotExists(style)
            : null;

        return new ImmutableTableColumnOptions
        {
            TotalRowLabel = options.TotalRowLabel,
            TotalRowFormula = options.TotalRowFormula,
            TotalRowFunction = options.TotalRowFunction,
            TotalRowStyleId = totalRowStyleId
        };
    }
}
