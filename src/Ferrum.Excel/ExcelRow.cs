using System.Text;

namespace Ferrum.Excel;

/// <summary>
/// One projected row. The row and any span it returns are valid only for the current callback.
/// </summary>
public readonly ref struct ExcelRow
{
    private readonly ref FerrumBatchView _view;
    private readonly int _index;
    private readonly ScanState _state;

    internal unsafe ExcelRow(ref FerrumBatchView view, int index, ScanState state)
    {
        _view = ref view;
        _index = index;
        _state = state;
    }

    public int SourceRow
    {
        get
        {
            unsafe
            {
                return checked((int)_view.SourceRows[_index]);
            }
        }
    }

    public int ColumnCount
    {
        get
        {
            unsafe
            {
                return checked((int)_view.ColumnCount);
            }
        }
    }

    public bool IsNull(int column) => Cell(column).Ty == (byte)ExcelCellKind.Null;

    public ExcelCellKind Kind(int column) => (ExcelCellKind)Cell(column).Ty;

    public ReadOnlySpan<byte> GetUtf8(int column)
    {
        var cell = Cell(column);
        if (cell.Ty != (byte)ExcelCellKind.Text)
            throw new InvalidOperationException($"Cell is {(ExcelCellKind)cell.Ty}, not text.");
        return Utf8(cell);
    }

    public string GetString(int column)
    {
        var cell = Cell(column);
        if (cell.Ty != (byte)ExcelCellKind.Text)
            throw new InvalidOperationException($"Cell is {(ExcelCellKind)cell.Ty}, not text.");
        var utf8 = Utf8(cell);
        // reserved0 == 1: reserved1 is the shared-string index. Decode that text once per scan.
        return cell.Reserved0 == 1
            ? _state.SharedStrings.Resolve(cell.Reserved1, utf8)
            : Encoding.UTF8.GetString(utf8);
    }

    public bool GetBoolean(int column)
    {
        var cell = Cell(column);
        if (cell.Ty != (byte)ExcelCellKind.Boolean)
            throw new InvalidOperationException($"Cell is {(ExcelCellKind)cell.Ty}, not a boolean.");
        return cell.BoolValue != 0;
    }

    public long GetInt64(int column)
    {
        var cell = Cell(column);
        if (cell.Ty != (byte)ExcelCellKind.Int64)
            throw new InvalidOperationException($"Cell is {(ExcelCellKind)cell.Ty}, not an integer.");
        return cell.IntValue;
    }

    public double GetDouble(int column)
    {
        var cell = Cell(column);
        return (ExcelCellKind)cell.Ty switch
        {
            ExcelCellKind.Float64 => cell.FloatValue,
            ExcelCellKind.Int64 => cell.IntValue,
            var kind => throw new InvalidOperationException($"Cell is {kind}, not a number."),
        };
    }

    public ExcelCellValue Copy(int column)
    {
        var cell = Cell(column);
        var kind = (ExcelCellKind)cell.Ty;
        return kind switch
        {
            ExcelCellKind.Null => new ExcelCellValue(kind, false, 0, 0, null),
            ExcelCellKind.Boolean => new ExcelCellValue(kind, cell.BoolValue != 0, 0, 0, null),
            ExcelCellKind.Int64 => new ExcelCellValue(kind, false, cell.IntValue, cell.IntValue, null),
            ExcelCellKind.Float64 => new ExcelCellValue(kind, false, 0, cell.FloatValue, null),
            ExcelCellKind.Text => new ExcelCellValue(kind, false, 0, 0, GetString(column)),
            _ => throw new InvalidOperationException($"Unknown cell kind {cell.Ty}."),
        };
    }

    private FerrumCell Cell(int column)
    {
        unsafe
        {
            if ((uint)column >= _view.ColumnCount)
                throw new ArgumentOutOfRangeException(nameof(column));
            var index = checked((_index * (int)_view.ColumnCount) + column);
            return _view.Cells[index];
        }
    }

    private ReadOnlySpan<byte> Utf8(FerrumCell cell)
    {
        unsafe
        {
            var end = (ulong)cell.StrOffset + cell.StrLen;
            if (end > _view.Utf8Len)
                throw new ExcelException(ExcelErrorCode.MalformedWorkbook, 0, 0, "String offset is outside the batch buffer.");
            return new ReadOnlySpan<byte>(_view.Utf8 + cell.StrOffset, checked((int)cell.StrLen));
        }
    }
}
