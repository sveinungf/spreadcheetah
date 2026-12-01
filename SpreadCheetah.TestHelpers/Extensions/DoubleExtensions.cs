#if NETSTANDARD2_0
namespace SpreadCheetah.TestHelpers.Extensions;

internal static class DoubleExtensions
{
    extension(double)
    {
        public static bool IsInteger(double value)
        {
            return (value - Math.Truncate(value)) == 0.0;
        }
    }
}
#endif
