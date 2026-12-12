using Sylvan.Data.Excel;
using SylvanExcelReader = Sylvan.Data.Excel.ExcelDataReader;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Streams with <c>ExcelSchema.NoHeaders</c> so the header row stays available and
/// RowNumber is the worksheet row. Numeric cells are read with GetDouble before any
/// accepted row allocates its strings.
/// </summary>
public sealed class SylvanWorksheetReader : IWorksheetReader
{
    public string Name => "Sylvan.Data.Excel";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        var options = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
        using var reader = SylvanExcelReader.Create(path, options);
        if (!reader.TryOpenWorksheet(sheet) || !string.Equals(reader.WorksheetName, sheet, StringComparison.Ordinal))
            throw new BaselineReadException($"Sheet not found: {sheet}");
        if (!reader.Read())
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");

        var headers = new string?[reader.FieldCount];
        for (var index = 0; index < headers.Length; index++)
        {
            if (reader.GetExcelDataType(index) == ExcelDataType.String)
                headers[index] = reader.GetString(index);
        }

        var mapped = ColumnSelection.Map(headers, columns, filterColumn, out var filterIndex);
        while (reader.Read())
        {
            var sourceRow = reader.RowNumber;
            if (atLeast is { } minimum && filterIndex >= 0)
            {
                var filter = Read(reader, filterIndex);
                if (!RowFilter.Accepts(filter, minimum, sheet, sourceRow, filterIndex + 1))
                    continue;
            }

            var cells = new CellValue[mapped.Length];
            for (var index = 0; index < mapped.Length; index++)
                cells[index] = Read(reader, mapped[index]);
            onRow(sourceRow, cells);
        }
    }

    private static CellValue Read(SylvanExcelReader reader, int ordinal)
    {
        switch (reader.GetExcelDataType(ordinal))
        {
            case ExcelDataType.Null:
                return CellValue.Null;
            case ExcelDataType.Numeric:
                var number = reader.GetDouble(ordinal);
                return NumericConversion.TryExactInt64(number, out var integer)
                    ? CellValue.FromInt64(integer)
                    : CellValue.FromFloat64(number);
            case ExcelDataType.String:
                return CellValue.FromText(reader.GetString(ordinal));
            case ExcelDataType.Boolean:
                return CellValue.FromBoolean(reader.GetBoolean(ordinal));
            case ExcelDataType.DateTime:
            case ExcelDataType.Error:
                throw new BaselineReadException($"Unsupported {reader.GetExcelDataType(ordinal)} value.");
            default:
                throw new BaselineReadException($"Unsupported cell type {reader.GetExcelDataType(ordinal)}.");
        }
    }
}
