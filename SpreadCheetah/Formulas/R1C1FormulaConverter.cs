using SpreadCheetah.Helpers;
using System.Buffers;
using System.Diagnostics;
using System.Globalization;

namespace SpreadCheetah.Formulas;

internal static class R1C1FormulaConverter
{
    private enum ReferenceKind
    {
        Cell,
        WholeRow,
        WholeColumn
    }

    private readonly struct ParsedReference
    {
        public required int Length { get; init; }
        public required ReferenceKind Kind { get; init; }
        public required bool RowRelative { get; init; }
        public required uint Row { get; init; }
        public required bool ColumnRelative { get; init; }
        public required int Column { get; init; }
    }

    // Accumulates the converted formula. The buffer is stack-allocated for short
    // formulas and rented from ArrayPool<char> otherwise (and on growth); Dispose
    // returns the rented array, if any.
    private ref struct OutputBuffer : IDisposable
    {
        private Span<char> _buffer;
        private char[]? _rented;
        private int _pos;

        public OutputBuffer(Span<char> buffer) => _buffer = buffer;

        public OutputBuffer(char[] rented)
        {
            _rented = rented;
            _buffer = rented;
        }

        public void Dispose()
        {
            if (_rented is not null)
            {
                ArrayPool<char>.Shared.Return(_rented);
                _rented = null;
            }
        }

        public readonly string BuildString() => _buffer.Slice(0, _pos).ToString();

        internal void EnsureCapacity(int additional)
        {
            if ((uint)(_pos + additional) <= (uint)_buffer.Length)
                return;

            var newCapacity = Math.Max(_buffer.Length * 2, _pos + additional);
            var newArray = ArrayPool<char>.Shared.Rent(newCapacity);
            _buffer.Slice(0, _pos).CopyTo(newArray);
            if (_rented is not null)
                ArrayPool<char>.Shared.Return(_rented);
            _rented = newArray;
            _buffer = newArray;
        }

        private void Append(char c) => _buffer[_pos++] = c;

        internal void FlushSegment(ReadOnlySpan<char> segment)
        {
            if (segment.IsEmpty)
                return;

            EnsureCapacity(segment.Length);
            for (var j = 0; j < segment.Length; j++)
                _buffer[_pos++] = segment[j];
        }

        // Writes the reference starting at <paramref name="start"/>, if it is a valid reference
        // that is not part of a longer identifier, and returns the index just after it.
        // Returns -1 if the text at <paramref name="start"/> is not such a reference.
        internal int TryWriteReference(string formula, int start, int row, int column)
        {
            var n = formula.Length;

            // After 'R' or 'C' a reference can only continue with a digit, '[', or (for 'R') the 'C' axis.
            // Anything else word-like (e.g. the 'O' in "ROUND") rules the reference out without parsing it.
            if (start + 1 < n)
            {
                var next = formula[start + 1];
                if (IsWordChar(next) && !char.IsAsciiDigit(next)
                    && !(formula[start] is 'R' or 'r' && next is 'C' or 'c'))
                {
                    return -1;
                }
            }

            if (!TryParseReference(formula, start, row, column, out var first))
                return -1;

            var afterFirst = start + first.Length;
            var rightChar = afterFirst < n ? formula[afterFirst] : '\0';

            // Combine into a range when followed by ':' and another reference.
            if (rightChar == ':' && TryParseReference(formula, afterFirst + 1, row, column, out var second))
            {
                var afterSecond = afterFirst + 1 + second.Length;
                var rightChar2 = afterSecond < n ? formula[afterSecond] : '\0';
                if (!IsWordChar(rightChar2) && rightChar2 is not ('[' or '!'))
                {
                    // A reference expands to at most 17 characters ("$1048576:$1048576").
                    EnsureCapacity(17 + 1 + 17);
                    WriteReference(first, selfDuplicate: false);
                    Append(':');
                    WriteReference(second, selfDuplicate: false);
                    return afterSecond;
                }
            }

            if (!IsWordChar(rightChar) && rightChar is not ('[' or '!'))
            {
                EnsureCapacity(17);
                WriteReference(first, selfDuplicate: true);
                return afterFirst;
            }

            return -1;
        }

        private void WriteReference(in ParsedReference reference, bool selfDuplicate)
        {
            switch (reference.Kind)
            {
                case ReferenceKind.Cell:
                    WriteColumnPart(reference);
                    WriteRowPart(reference);
                    break;
                case ReferenceKind.WholeRow:
                    // A whole row reference in the A1 notation has the form "5:5".
                    WriteRowPart(reference);
                    if (selfDuplicate)
                    {
                        Append(':');
                        WriteRowPart(reference);
                    }

                    break;
                default:
                    // A whole column reference in the A1 notation has the form "C:C".
                    WriteColumnPart(reference);
                    if (selfDuplicate)
                    {
                        Append(':');
                        WriteColumnPart(reference);
                    }

                    break;
            }
        }

        private void WriteRowPart(in ParsedReference reference)
        {
            if (!reference.RowRelative)
                Append('$');

            var success = reference.Row.TryFormat(_buffer.Slice(_pos), out var written, provider: NumberFormatInfo.InvariantInfo);
            Debug.Assert(success && written > 0);
            _pos += written;
        }

        private void WriteColumnPart(in ParsedReference reference)
        {
            if (!reference.ColumnRelative)
                Append('$');

            // The column is already bounds-checked and the buffer has room, so write its name directly.
            var colNum = reference.Column - 1;
            Debug.Assert((uint)colNum < SpreadsheetConstants.MaxNumberOfColumns);
            var success = SpreadsheetUtility.TryGetColumnNameInternal(colNum, _buffer[_pos..], out var written);
            Debug.Assert(success && written > 0);
            _pos += written;
        }

        // Writes a string literal ("...") or a quoted sheet name ('...'), including the surrounding delimiters.
        // The delimiter can be escaped by doubling it.
        internal int AppendDelimited(string s, int i, char delimiter)
        {
            var n = s.Length;
            _buffer[_pos++] = s[i];
            i++;

            while (i < n)
            {
                var c = s[i];
                _buffer[_pos++] = c;
                i++;

                if (c == delimiter)
                {
                    if (i < n && s[i] == delimiter)
                    {
                        _buffer[_pos++] = delimiter;
                        i++;
                        continue;
                    }

                    break;
                }
            }

            return i;
        }
    }

    /// <summary>
    /// Converts a formula in the R1C1 reference style to the A1 reference style.
    /// <paramref name="row"/> and <paramref name="column"/> are the 1-based position of the cell that the formula belongs to,
    /// which is used as the anchor for relative references.
    /// </summary>
    public static string ToA1(string? formula, int row, int column)
    {
        if (formula is not { Length: > 0 })
            return "";

        var n = formula.Length;
        // +16 headroom: one reference can expand by at most 16 chars (e.g. "R1048576" -> "$1048576:$1048576").
        var output = n <= 1024
            ? new OutputBuffer(stackalloc char[n + 16])
            : new OutputBuffer(ArrayPool<char>.Shared.Rent(n + 16));
        try
        {
            var input = formula.AsSpan();
            var i = 0;
            var segmentStart = 0;

            while (i < n)
            {
                var c = input[i];

                if (c is '"' or '\'')
                {
                    output.FlushSegment(input.Slice(segmentStart, i - segmentStart));
                    // The delimited section is copied verbatim, so its length bounds the additional space needed.
                    output.EnsureCapacity(n - i);
                    i = output.AppendDelimited(formula, i, c);
                    segmentStart = i;
                    continue;
                }

                if (c is 'R' or 'r' or 'C' or 'c' && (i == 0 || !IsWordChar(input[i - 1])))
                {
                    output.FlushSegment(input.Slice(segmentStart, i - segmentStart));
                    segmentStart = i;
                    var next = output.TryWriteReference(formula, i, row, column);
                    if (next >= 0)
                    {
                        i = next;
                        segmentStart = i;
                        continue;
                    }
                }

                i++;
            }

            output.FlushSegment(input.Slice(segmentStart, n - segmentStart));
            return output.BuildString();
        }
        finally
        {
            output.Dispose();
        }
    }


    // Parsing is kept separate from OutputBuffer even though only TryWriteReference calls this.
#pragma warning disable S3398
    private static bool TryParseReference(string s, int start, int anchorRow, int anchorColumn, out ParsedReference reference)
    {
        reference = default;

        var n = s.Length;
        if (start >= n)
            return false;

        var j = start;
        var c = s[j];

        var hasRow = false;
        var hasColumn = false;
        bool rowRelative = true, columnRelative = true;
        int rowValue = 0, columnValue = 0;

        if (c is 'R' or 'r')
        {
            j++;
            hasRow = true;
            if (!TryParseAxis(s, ref j, out rowRelative, out rowValue))
                return false;

            if (j < n && s[j] is 'C' or 'c')
            {
                j++;
                hasColumn = true;
                if (!TryParseAxis(s, ref j, out columnRelative, out columnValue))
                    return false;
            }
        }
        else if (c is 'C' or 'c')
        {
            j++;
            hasColumn = true;
            if (!TryParseAxis(s, ref j, out columnRelative, out columnValue))
                return false;
        }
        else
        {
            return false;
        }

        var length = j - start;
        var kind = (hasRow, hasColumn) switch
        {
            (true, true) => ReferenceKind.Cell,
            (true, false) => ReferenceKind.WholeRow,
            _ => ReferenceKind.WholeColumn
        };

        var row = hasRow ? Resolve(rowRelative, rowValue, anchorRow, SpreadsheetConstants.MaxNumberOfRows, s) : 0;
        var column = hasColumn ? Resolve(columnRelative, columnValue, anchorColumn, SpreadsheetConstants.MaxNumberOfColumns, s) : 0;

        reference = new ParsedReference
        {
            Column = column,
            ColumnRelative = columnRelative,
            Kind = kind,
            Length = length,
            Row = (uint)row,
            RowRelative = rowRelative
        };

        return true;
    }
#pragma warning restore S3398

    private static bool TryParseAxis(string s, ref int j, out bool relative, out int value)
    {
        var n = s.Length;
        relative = true;
        value = 0;

        if (j < n && s[j] == '[')
        {
            j++;
            var negative = false;
            if (j < n && (s[j] == '-' || s[j] == '+'))
            {
                negative = s[j] == '-';
                j++;
            }

            if (!TryReadNumber(s, ref j, out var offset))
                return false;
            if (j >= n || s[j] != ']')
                return false;

            j++;
            value = negative ? -offset : offset;
            return true;
        }

        if (j < n && char.IsAsciiDigit(s[j]))
        {
            TryReadNumber(s, ref j, out value);
            relative = false;
        }

        return true;
    }

    private static bool TryReadNumber(string s, ref int j, out int value)
    {
        var n = s.Length;
        var start = j;
        long acc = 0;
        while (j < n && char.IsAsciiDigit(s[j]))
        {
            acc = acc * 10 + (s[j] - '0');
            if (acc > SpreadsheetConstants.MaxNumberOfRows)
                acc = SpreadsheetConstants.MaxNumberOfRows + 1; // Cap to avoid overflow; will fail the bounds check.
            j++;
        }

        value = (int)acc;
        return j > start;
    }

    private static int Resolve(bool relative, int value, int anchor, int max, string formula)
    {
        var result = relative ? anchor + value : value;
        if ((uint)(result - 1) >= (uint)max)
            ThrowHelper.R1C1ReferenceOutOfBounds(formula);

        return result;
    }

    private static bool IsWordChar(char c) => c < 128
        ? char.IsAsciiLetterOrDigit(c) || c is '_' or '.'
        : char.IsLetterOrDigit(c);
}
