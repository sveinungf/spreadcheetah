using System.Buffers;
using System.Runtime.CompilerServices;
using System.Text.Unicode;

namespace SpreadCheetah.Helpers;

internal static class XmlUtility
{
#if NET8_0_OR_GREATER
    private static ReadOnlySpan<char> CharsToEscape =>
    [
        '\x00',
        '\x01',
        '\x02',
        '\x03',
        '\x04',
        '\x05',
        '\x06',
        '\x07',
        '\x08',
        '\x0b',
        '\x0c',
        '\x0e',
        '\x0f',
        '\x10',
        '\x11',
        '\x12',
        '\x13',
        '\x14',
        '\x15',
        '\x16',
        '\x17',
        '\x18',
        '\x19',
        '\x1a',
        '\x1b',
        '\x1c',
        '\x1d',
        '\x1e',
        '\x1f',
        '"',
        '&',
        '\'',
        '<',
        '>',
        '_'
    ];

    private static readonly System.Buffers.SearchValues<char> CharsToEscapeSearchValues = System.Buffers.SearchValues.Create(CharsToEscape);

    private static int IndexOfCharToEscape(ReadOnlySpan<char> source)
    {
        var offset = 0;
        while (true)
        {
            var index = source.Slice(offset).IndexOfAny(CharsToEscapeSearchValues);
            if (index == -1)
                return -1;

            index += offset;
            if (source[index] != '_' || IsEscapeSequenceStart(source.Slice(index)))
                return index;

            offset = index + 1;
        }
    }
#else
    private static int IndexOfCharToEscape(ReadOnlySpan<char> source)
    {
        for (var i = 0; i < source.Length; ++i)
        {
            var c = source[i];
            if (c > '>')
            {
                if (c == '_' && IsEscapeSequenceStart(source.Slice(i)))
                    return i;

                continue;
            }

            if (c <= '\x1f')
            {
                switch (c)
                {
                    case '\t':
                    case '\n':
                    case '\r':
                        continue;
                }

                return i;
            }

            switch (c)
            {
                case '"':
                case '&':
                case '\'':
                case '<':
                case '>':
                    return i;
            }
        }

        return -1;
    }
#endif

    /// <summary>
    /// Excel reads <c>_xHHHH_</c> in any string as an escaped UTF-16 code unit.
    /// An underscore that starts such a sequence must itself be written as <c>_x005F_</c>.
    /// </summary>
    private static bool IsEscapeSequenceStart(ReadOnlySpan<char> source)
    {
        return source.Length >= 7
            && source[1] == 'x'
            && IsHexDigit(source[2])
            && IsHexDigit(source[3])
            && IsHexDigit(source[4])
            && IsHexDigit(source[5])
            && source[6] == '_';
    }

    private static bool IsHexDigit(char c)
    {
        return (uint)(c - '0') <= 9 || (uint)((c | 0x20) - 'a') <= 5;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool TryXmlEncodeToUtf8(ReadOnlySpan<char> source, Span<byte> destination, out int charsRead, out int bytesWritten)
    {
        charsRead = 0;
        bytesWritten = 0;

        if (source.IsEmpty)
            return true;

        if (destination.IsEmpty)
            return false;

        var index = IndexOfCharToEscape(source);
        if (index == -1)
        {
            var status = Utf8.FromUtf16(source, destination, out charsRead, out bytesWritten);
            return status is OperationStatus.Done;
        }

        return TryXmlEncodeToUtf8WithEscapes(source, destination, index, out charsRead, out bytesWritten);
    }

    private static bool TryXmlEncodeToUtf8WithEscapes(ReadOnlySpan<char> source, Span<byte> destination,
        int index, out int charsRead, out int bytesWritten)
    {
        charsRead = 0;
        bytesWritten = 0;

        while (index != -1)
        {
            if (index > 0)
            {
                var regularChars = source.Slice(0, index);
                var status = Utf8.FromUtf16(regularChars, destination, out var regularCharsRead, out var regularBytesWritten);
                charsRead += regularCharsRead;
                bytesWritten += regularBytesWritten;
                if (status is OperationStatus.DestinationTooSmall)
                    return false;

                source = source.Slice(index);
                destination = destination.Slice(regularBytesWritten);
            }

            var replacement = source[0] switch
            {
                '"' => "&quot;"u8,
                '&' => "&amp;"u8,
                '\'' => "&apos;"u8,
                '<' => "&lt;"u8,
                '>' => "&gt;"u8,
                '_' => "_x005F_"u8,
                _ => []
            };

            if (replacement.Length > 0)
            {
                if (!replacement.TryCopyTo(destination))
                    return false;

                bytesWritten += replacement.Length;
                destination = destination.Slice(replacement.Length);
            }

            charsRead++;
            source = source.Slice(1);

            index = IndexOfCharToEscape(source);
        }

        var finalStatus = Utf8.FromUtf16(source, destination, out var finalCharsRead, out var finalBytesWritten);
        charsRead += finalCharsRead;
        bytesWritten += finalBytesWritten;
        return finalStatus is OperationStatus.Done;
    }
}
