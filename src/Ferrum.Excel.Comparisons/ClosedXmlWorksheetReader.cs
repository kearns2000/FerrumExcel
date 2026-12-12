using ClosedXML.Excel;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// ClosedXML loads the workbook, then <see cref="IXLWorksheet.RowsUsed"/> walks populated rows.
/// Filter cells are inspected through <see cref="XLCellValue"/> before text is materialized.
/// </summary>
public sealed class ClosedXmlWorksheetReader : IWorksheetReader
{
    public string Name => "ClosedXML";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        using var workbook = new XLWorkbook(path);
        IXLWorksheet? worksheet = null;
        foreach (var candidate in workbook.Worksheets)
        {
            if (candidate.Name == sheet)
            {
                worksheet = candidate;
                break;
            }
        }

        if (worksheet is null)
            throw new BaselineReadException($"Sheet not found: {sheet}");

        int[]? mapped = null;
        var filterIndex = -1;
        foreach (var row in worksheet.RowsUsed())
        {
            if (mapped is null)
            {
                var last = row.LastCellUsed()?.Address.ColumnNumber ?? 0;
                var headers = new string?[last];
                for (var column = 1; column <= last; column++)
                {
                    var value = row.Cell(column).Value;
                    if (value.IsText)
                        headers[column - 1] = value.GetText();
                }

                mapped = ColumnSelection.Map(headers, columns, filterColumn, out filterIndex);
                continue;
            }

            var sourceRow = row.RowNumber();
            if (atLeast is { } minimum && filterIndex >= 0)
            {
                var filter = Read(row.Cell(filterIndex + 1).Value);
                if (!RowFilter.Accepts(filter, minimum, sheet, sourceRow, filterIndex + 1))
                    continue;
            }

            var cells = new CellValue[mapped.Length];
            for (var index = 0; index < mapped.Length; index++)
                cells[index] = Read(row.Cell(mapped[index] + 1).Value);
            onRow(sourceRow, cells);
        }

        if (mapped is null)
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");
    }

    private static CellValue Read(XLCellValue value)
    {
        if (value.IsBlank)
            return CellValue.Null;
        if (value.IsNumber)
        {
            var number = value.GetNumber();
            return NumericConversion.TryExactInt64(number, out var integer)
                ? CellValue.FromInt64(integer)
                : CellValue.FromFloat64(number);
        }

        if (value.IsText)
            return CellValue.FromText(value.GetText());
        if (value.IsBoolean)
            return CellValue.FromBoolean(value.GetBoolean());
        throw new BaselineReadException($"Unsupported cell type {value.Type}.");
    }
}
