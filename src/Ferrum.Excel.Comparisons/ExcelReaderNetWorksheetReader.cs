using ExcelReader.Core.Reader;
using ExcelReader.Core.Reader.Xlsx;
using ReaderExcel = ExcelReader.Core.Reader.Excel;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Uses the xlsx workbook and the row indexer. <see cref="Cell.TryGetDouble"/> runs before
/// <see cref="Cell.GetString"/>, which is the allocating conversion. The public row type does
/// not expose a worksheet row index, so contiguous sheets use the enumeration position.
/// </summary>
public sealed class ExcelReaderNetWorksheetReader : IWorksheetReader
{
    public string Name => "ExcelReader.NET";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        // 1M-row Standard sheet inflates past the 512 MiB default (~1.45 GiB).
        var options = new ExcelReaderOptions { MaxTotalDecompressedBytes = 2L * 1024 * 1024 * 1024 };
        using var workbook = ReaderExcel.FromXlsxFile(path, options);
        XlsxSheet? match = null;
        foreach (var candidate in workbook.Sheets)
        {
            if (string.Equals(candidate.Name, sheet, StringComparison.Ordinal))
            {
                match = candidate;
                break;
            }
        }

        if (match is null)
            throw new BaselineReadException($"Sheet not found: {sheet}");

        var sourceRow = 0;
        int[]? mapped = null;
        var filterIndex = -1;
        foreach (var row in match.Value)
        {
            sourceRow++;
            if (mapped is null)
            {
                var headers = new string?[row.ColumnCount];
                for (var index = 0; index < headers.Length; index++)
                {
                    var cell = row[index];
                    if (cell.Type == CellType.ExcelString)
                        headers[index] = cell.GetString();
                }

                mapped = ColumnSelection.Map(headers, columns, filterColumn, out filterIndex);
                continue;
            }

            if (atLeast is { } minimum && filterIndex >= 0)
            {
                var filter = Read(row[filterIndex]);
                if (!RowFilter.Accepts(filter, minimum, sheet, sourceRow, filterIndex + 1))
                    continue;
            }

            var cells = new CellValue[mapped.Length];
            for (var index = 0; index < mapped.Length; index++)
                cells[index] = Read(row[mapped[index]]);
            onRow(sourceRow, cells);
        }

        if (mapped is null)
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");
    }

    private static CellValue Read(Cell cell)
    {
        switch (cell.Type)
        {
            case CellType.Empty:
                return CellValue.Null;
            case CellType.Number:
                if (!cell.TryGetDouble(out var number))
                    throw new BaselineReadException("Number cell did not expose a double.");
                return NumericConversion.TryExactInt64(number, out var integer)
                    ? CellValue.FromInt64(integer)
                    : CellValue.FromFloat64(number);
            case CellType.ExcelString:
                return CellValue.FromText(cell.GetString());
            case CellType.Boolean:
                var bytes = cell.Value;
                if (bytes.Length == 1 && bytes[0] == (byte)'1')
                    return CellValue.FromBoolean(true);
                if (bytes.Length == 1 && bytes[0] == (byte)'0')
                    return CellValue.FromBoolean(false);
                var rendered = cell.GetString();
                return CellValue.FromBoolean(rendered is "1" or "TRUE" or "true");
            case CellType.Date:
                throw new BaselineReadException("Unsupported date value.");
            case CellType.Error:
                throw new BaselineReadException("Unsupported error value.");
            default:
                throw new BaselineReadException($"Unsupported cell type {cell.Type}.");
        }
    }
}
