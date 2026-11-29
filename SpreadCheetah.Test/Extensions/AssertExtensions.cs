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
                NullableValue<bool> { Value: { } boolValue } => AssertEqual(boolValue, actual.BoolValue),
                NullableValue<int> { Value: { } intValue } => AssertEqual(intValue, actual.IntValue),
                NullableValue<long> { Value: { } longValue } => AssertEqual(longValue, actual.LongValue),
                NullableValue<float> { Value: { } floatValue } => AssertEqual(floatValue, actual.FloatValue),
                NullableValue<double> { Value: { } doubleValue } => AssertEqual(doubleValue, actual.DoubleValue),
                NullableValue<decimal> { Value: { } decimalValue } => AssertEqual((double)decimalValue, actual.DoubleValue),
                NullableValue<DateTime> { Value: { } dateTimeValue } => AssertEqual(dateTimeValue, actual.DateTimeValue),
                string stringValue => AssertEqual(stringValue, actual.StringValue),
                _ => AssertTrue(actual.IsNull)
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
