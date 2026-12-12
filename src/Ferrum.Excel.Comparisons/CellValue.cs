namespace Ferrum.Excel.Comparisons;

public enum CellKind
{
    Null,
    Text,
    Int64,
    Float64,
    Boolean,
}

public readonly record struct CellValue(CellKind Kind, string? Text, long Int64, double Float64, bool Boolean)
{
    public static CellValue Null { get; } = new(CellKind.Null, null, 0, 0, false);

    public static CellValue FromText(string text) => new(CellKind.Text, text, 0, 0, false);

    public static CellValue FromInt64(long value) => new(CellKind.Int64, null, value, value, false);

    public static CellValue FromFloat64(double value) => new(CellKind.Float64, null, 0, value, false);

    public static CellValue FromBoolean(bool value) => new(CellKind.Boolean, null, 0, 0, value);

    public bool IsNumeric => Kind is CellKind.Int64 or CellKind.Float64;

    public double AsDouble => Kind switch
    {
        CellKind.Int64 => Int64,
        CellKind.Float64 => Float64,
        _ => throw new BaselineReadException($"Cell is {Kind}, not numeric."),
    };
}

public delegate void RowHandler(int sourceRow, IReadOnlyList<CellValue> cells);

public interface IWorksheetReader
{
    string Name { get; }

    void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow);
}
