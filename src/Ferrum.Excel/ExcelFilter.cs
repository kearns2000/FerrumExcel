namespace Ferrum.Excel;

/// <summary>A numeric lower bound applied in the native scanner before a row is transferred.</summary>
public readonly record struct ExcelFilter
{
    private ExcelFilter(string column, long minimum)
    {
        ArgumentException.ThrowIfNullOrEmpty(column);
        Column = column;
        Minimum = minimum;
    }

    public string Column { get; }

    public long Minimum { get; }

    public static ExcelFilter AtLeast(string column, long minimum) => new(column, minimum);
}
