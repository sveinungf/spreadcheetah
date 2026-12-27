using SpreadCheetah.Helpers;
using SpreadCheetah.Tables;
using SpreadCheetah.Tables.Internal;

namespace SpreadCheetah.MetadataXml.Tables;

internal struct TableColumnXmlPart(
    SpreadsheetBuffer buffer,
    int columnIndex,
    string headerName,
    ImmutableTableColumnOptions? options,
    int rowNumber,
    int columnNumber)
{
    private Element _next;
    private BufferWriteProgress _progress;
    private string? _formulaText;

#pragma warning disable EPS12 // A struct member can be made readonly
    public bool TryWrite()
#pragma warning restore EPS12 // A struct member can be made readonly
    {
        while (MoveNext())
        {
            if (!Current)
                return false;
        }

        return true;
    }

    public bool Current { get; private set; }

    public bool MoveNext()
    {
        Current = _next switch
        {
            Element.Header => TryWriteHeader(),
            Element.Name => TryWriteName(),
            Element.Label => TryWriteLabel(),
            Element.Function => TryWriteFunction(),
            Element.Formula => TryWriteFormula(),
            _ => TryWriteFooter()
        };

        if (Current)
        {
            _progress = default;
            ++_next;
        }

        return _next < Element.Done;
    }

    private readonly bool TryWriteHeader()
    {
        return buffer.TryWrite($"{"<tableColumn id=\""u8}{columnIndex + 1}{"\""u8}");
    }

    private bool TryWriteName()
    {
        return buffer.TryWrite(
            _progress, out _progress,
            $"{" name=\""u8}{headerName}{"\""u8}");
    }

    private bool TryWriteLabel()
    {
        if (options?.TotalRowLabel is not { } label)
            return true;

        return buffer.TryWrite(
            _progress, out _progress,
            $"{" totalsRowLabel=\""u8}{label}{"\""u8}");
    }

    private readonly bool TryWriteFunction()
    {
        if (options?.TotalRowFunction is not { } function)
            return true;

        var functionAttributeValue = GetFunctionAttributeValue(function);
        return buffer.TryWrite($"{" totalsRowFunction=\""u8}{functionAttributeValue}{"\""u8}");
    }

    private bool TryWriteFormula()
    {
        if (options?.TotalRowFormula is not { } formula)
            return true;

        _formulaText ??= formula.GetFormulaText(rowNumber, columnNumber);

        return buffer.TryWrite(
            _progress, out _progress,
            $"{" totalsRowFunction=\"custom\"><totalsRowFormula>"u8}" +
            $"{_formulaText}" +
            $"{"</totalsRowFormula>"u8}");
    }

    private readonly bool TryWriteFooter()
    {
        var footer = options?.TotalRowFormula is null
            ? "/>"u8
            : "</tableColumn>"u8;

        return buffer.TryWrite(footer);
    }

    private static ReadOnlySpan<byte> GetFunctionAttributeValue(TableTotalRowFunction function) => function switch
    {
        TableTotalRowFunction.Average => "average"u8,
        TableTotalRowFunction.Count => "count"u8,
        TableTotalRowFunction.CountNumbers => "countNums"u8,
        TableTotalRowFunction.Maximum => "max"u8,
        TableTotalRowFunction.Minimum => "min"u8,
        TableTotalRowFunction.StandardDeviation => "stdDev"u8,
        TableTotalRowFunction.Sum => "sum"u8,
        _ => "var"u8
    };

    private enum Element
    {
        Header,
        Name,
        Label,
        Function,
        Formula,
        Footer,
        Done
    }
}
