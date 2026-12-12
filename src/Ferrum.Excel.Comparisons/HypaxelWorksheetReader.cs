using Hypaxel;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Streams with <see cref="XlsxReader"/>. Columns are 1-based. Filter cells use
/// <see cref="XlsxRow.TryGetDouble"/> before any accepted row allocates strings.
/// </summary>
public sealed class HypaxelWorksheetReader : IWorksheetReader
{
    public string Name => "Hypaxel";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        using var workbook = XlsxReader.Open(path);
        using var rows = workbook.OpenWorksheet(sheet);

        int[]? mapped = null;
        var filterIndex = -1;
        while (rows.Read())
        {
            var row = rows.Row;
            if (mapped is null)
            {
                var last = row.LastColumn;
                var headers = new string?[Math.Max(last, 0)];
                for (var column = 1; column <= last; column++)
                {
                    if (row.TryGetString(column, out var text))
                        headers[column - 1] = text;
                }

                mapped = ColumnSelection.Map(headers, columns, filterColumn, out filterIndex);
                continue;
            }

            var sourceRow = row.Number;
            if (atLeast is { } minimum && filterIndex >= 0)
            {
                var filter = Read(row, filterIndex + 1);
                if (!RowFilter.Accepts(filter, minimum, sheet, sourceRow, filterIndex + 1))
                    continue;
            }

            var cells = new CellValue[mapped.Length];
            for (var index = 0; index < mapped.Length; index++)
                cells[index] = Read(row, mapped[index] + 1);
            onRow(sourceRow, cells);
        }

        if (mapped is null)
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");
    }

    private static CellValue Read(XlsxRow row, int column)
    {
        var kind = row.GetKind(column);
        switch (kind)
        {
            case ExcelValueKind.Empty:
                return CellValue.Null;
            case ExcelValueKind.Number:
                if (!row.TryGetDouble(column, out var number))
                    throw new BaselineReadException("Number cell did not expose a double.");
                return NumericConversion.TryExactInt64(number, out var integer)
                    ? CellValue.FromInt64(integer)
                    : CellValue.FromFloat64(number);
            case ExcelValueKind.String:
                if (!row.TryGetString(column, out var text))
                    throw new BaselineReadException("String cell did not expose text.");
                return CellValue.FromText(text);
            case ExcelValueKind.Boolean:
                if (!row.TryGetBoolean(column, out var flag))
                    throw new BaselineReadException("Boolean cell did not expose a value.");
                return CellValue.FromBoolean(flag);
            case ExcelValueKind.DateTime:
                throw new BaselineReadException("Unsupported date value.");
            case ExcelValueKind.Error:
                throw new BaselineReadException("Unsupported error value.");
            default:
                throw new BaselineReadException($"Unsupported cell type {kind}.");
        }
    }
}
