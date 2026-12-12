namespace Ferrum.Excel;

/// <summary>A scan failed before or while reading the worksheet.</summary>
public sealed class ExcelException : Exception
{
    public ExcelException(ExcelErrorCode code, uint row, uint column, string message)
        : base(message)
    {
        Code = code;
        Row = row;
        Column = column;
    }

    public ExcelErrorCode Code { get; }

    /// <summary>One-based source row, or zero when the failure is not a cell.</summary>
    public uint Row { get; }

    /// <summary>One-based source column, or zero when the failure is not a cell.</summary>
    public uint Column { get; }
}

public enum ExcelErrorCode
{
    EmptyName = 1,
    DuplicateName = 2,
    SheetNotFound = 3,
    HeaderNotFound = 4,
    AmbiguousHeader = 5,
    NonNumericFilter = 6,
    UnsupportedValue = 7,
    OversizedRow = 8,
    InvalidSettings = 9,
    MalformedWorkbook = 10,
    Io = 11,
    Callback = 12,
    AbiMismatch = 100,
    Panic = 101,
}
