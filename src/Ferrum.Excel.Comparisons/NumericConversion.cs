namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Converts an IEEE-754 number to <see cref="long"/> only when the conversion is exact.
/// Magnitudes above 2^53 are rejected because not every integer is representable.
/// </summary>
public static class NumericConversion
{
    public const double MaxExactInteger = 9007199254740992d;

    public static bool TryExactInt64(double value, out long result)
    {
        result = 0;
        if (!double.IsFinite(value) || value != Math.Truncate(value))
            return false;
        if (Math.Abs(value) > MaxExactInteger)
            return false;
        result = (long)value;
        return true;
    }
}
