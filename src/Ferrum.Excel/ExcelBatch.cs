namespace Ferrum.Excel;

/// <summary>A borrowed batch. Valid only until the callback returns.</summary>
public readonly ref struct ExcelBatch
{
    private readonly ref FerrumBatchView _view;
    private readonly ScanState _state;

    internal unsafe ExcelBatch(ref FerrumBatchView view, ScanState state)
    {
        _view = ref view;
        _state = state;
    }

    public int RowCount
    {
        get
        {
            unsafe
            {
                return checked((int)_view.RowCount);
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

    public ExcelRow this[int index]
    {
        get
        {
            if ((uint)index >= (uint)RowCount)
                throw new ArgumentOutOfRangeException(nameof(index));
            unsafe
            {
                return new ExcelRow(ref _view, index);
            }
        }
    }

    public void Stop() => _state.StopRequested = true;

    public Enumerator GetEnumerator() => new(this);

    public ref struct Enumerator
    {
        private readonly ExcelBatch _batch;
        private int _index;

        internal Enumerator(ExcelBatch batch)
        {
            _batch = batch;
            _index = -1;
        }

        public ExcelRow Current => _batch[_index];

        public bool MoveNext()
        {
            var next = _index + 1;
            if (next >= _batch.RowCount)
                return false;
            _index = next;
            return true;
        }
    }
}

internal sealed class ScanState(ExcelBatchCallback callback)
{
    public ExcelBatchCallback Callback { get; } = callback;

    public System.Runtime.ExceptionServices.ExceptionDispatchInfo? Exception { get; set; }

    public bool StopRequested { get; set; }
}
