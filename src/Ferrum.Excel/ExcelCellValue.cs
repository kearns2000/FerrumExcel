namespace Ferrum.Excel;

/// <summary>An owned copy of one cell. It stays valid after the scan moves on.</summary>
public readonly struct ExcelCellValue
{
    public ExcelCellKind Kind { get; }

    public bool Boolean { get; }

    public long Int64 { get; }

    public double Float64 { get; }

    public string? Text { get; }

    public bool IsNull => Kind == ExcelCellKind.Null;

    internal ExcelCellValue(ExcelCellKind kind, bool boolean, long int64, double float64, string? text)
    {
        Kind = kind;
        Boolean = boolean;
        Int64 = int64;
        Float64 = float64;
        Text = text;
    }

    public string GetString() =>
        Kind == ExcelCellKind.Text ? Text! : throw new InvalidOperationException($"Cell is {Kind}, not text.");

    public bool GetBoolean() =>
        Kind == ExcelCellKind.Boolean ? Boolean : throw new InvalidOperationException($"Cell is {Kind}, not a boolean.");

    public long GetInt64() =>
        Kind == ExcelCellKind.Int64 ? Int64 : throw new InvalidOperationException($"Cell is {Kind}, not an integer.");

    public double GetDouble() => Kind switch
    {
        ExcelCellKind.Float64 => Float64,
        ExcelCellKind.Int64 => Int64,
        _ => throw new InvalidOperationException($"Cell is {Kind}, not a number."),
    };
}
