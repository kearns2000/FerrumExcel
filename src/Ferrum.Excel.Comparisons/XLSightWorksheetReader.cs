using XLSight;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Uses the borrowed <see cref="ExcelWorkbook.GetSheetReader"/> path (not snapshot
/// <c>StreamSheet</c>). Filter cells use <see cref="ExcelCellValue.TryGetNumber"/> before
/// accepted rows allocate text.
/// </summary>
public sealed class XLSightWorksheetReader : IWorksheetReader
{
    public string Name => "XLSight";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        using var workbook = ExcelWorkbook.Open(path);
        using var reader = workbook.GetSheetReader(sheet);

        int[]? mapped = null;
        var filterIndex = -1;
        while (reader.Read())
        {
            var row = reader.Current;
            if (mapped is null)
            {
                var last = row.CellCount == 0 ? 0 : row.StartColumn + row.CellCount - 1;
                var headers = new string?[Math.Max(last, 0)];
                for (var column = 1; column <= last; column++)
                {
                    var cell = row.GetCell(column);
                    if (cell.TryGetText(out var text) && text is not null)
                        headers[column - 1] = text;
                }

                mapped = ColumnSelection.Map(headers, columns, filterColumn, out filterIndex);
                continue;
            }

            var sourceRow = row.RowIndex;
            if (atLeast is { } minimum && filterIndex >= 0)
            {
                var filter = Read(row.GetCell(filterIndex + 1));
                if (!RowFilter.Accepts(filter, minimum, sheet, sourceRow, filterIndex + 1))
                    continue;
            }

            var cells = new CellValue[mapped.Length];
            for (var index = 0; index < mapped.Length; index++)
                cells[index] = Read(row.GetCell(mapped[index] + 1));
            onRow(sourceRow, cells);
        }

        if (mapped is null)
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");
    }

    private static CellValue Read(ExcelCellValue cell)
    {
        switch (cell.CellType)
        {
            case CellType.Empty:
                return CellValue.Null;
            case CellType.Number:
                if (!cell.TryGetNumber(out var number))
                    throw new BaselineReadException("Number cell did not expose a double.");
                return NumericConversion.TryExactInt64(number, out var integer)
                    ? CellValue.FromInt64(integer)
                    : CellValue.FromFloat64(number);
            case CellType.Text:
                if (!cell.TryGetText(out var text) || text is null)
                    throw new BaselineReadException("Text cell did not expose a string.");
                return CellValue.FromText(text);
            case CellType.Boolean:
                if (!cell.TryGetBoolean(out var flag))
                    throw new BaselineReadException("Boolean cell did not expose a value.");
                return CellValue.FromBoolean(flag);
            case CellType.Date:
                throw new BaselineReadException("Unsupported date value.");
            case CellType.Error:
                throw new BaselineReadException("Unsupported error value.");
            case CellType.Formula:
                throw new BaselineReadException("Unsupported formula value.");
            default:
                throw new BaselineReadException($"Unsupported cell type {cell.CellType}.");
        }
    }
}
