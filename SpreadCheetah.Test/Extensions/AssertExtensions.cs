using SpreadCheetah.Test.Helpers;
using SpreadCheetah.TestHelpers.Interfaces;

namespace SpreadCheetah.Test.Extensions;

internal static class AssertExtensions
{
    extension(Assert)
    {
#pragma warning disable CA1508 // Avoid dead conditional code
        public static void EqualCellValue(CellValue expected, IWorksheetCellValue actual)
        {
            _ = expected switch
            {
                bool boolValue => AssertEqual(boolValue, actual.BoolValue),
                int intValue => AssertEqual(intValue, actual.IntValue),
                long longValue => AssertEqual(longValue, actual.LongValue),
                float floatValue => AssertEqual(floatValue, actual.FloatValue),
                double doubleValue => AssertEqual(doubleValue, actual.DoubleValue),
                decimal decimalValue => AssertEqual((double)decimalValue, actual.DoubleValue),
                string stringValue => AssertEqual(stringValue, actual.StringValue),
                DateTime dateTimeValue => AssertEqual(dateTimeValue, actual.DateTimeValue),
                null => AssertTrue(actual.IsNull)
            };
        }
#pragma warning restore CA1508 // Avoid dead conditional code
    }

    private static bool AssertEqual<T>(T expected, T actual)
    {
        Assert.Equal(expected, actual);
        return true;
    }

    private static bool AssertTrue(bool condition)
    {
        Assert.True(condition);
        return true;
    }
}
