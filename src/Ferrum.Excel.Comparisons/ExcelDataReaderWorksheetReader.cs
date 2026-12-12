using System.Text;
using ExcelDataReader;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Uses <see cref="ExcelReaderFactory.CreateOpenXmlReader"/>, the xlsx-specific path.
/// GetFieldType selects a typed getter so rejected rows do not allocate strings.
/// Depth is a zero-based row index on this reader.
/// </summary>
public sealed class ExcelDataReaderWorksheetReader : IWorksheetReader
{
    static ExcelDataReaderWorksheetReader()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public string Name => "ExcelDataReader";

    public void Scan(
        string path,
        string sheet,
        IReadOnlyList<string> columns,
        string? filterColumn,
        long? atLeast,
        RowHandler onRow)
    {
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using var reader = ExcelReaderFactory.CreateOpenXmlReader(stream);
        var found = false;
        do
        {
            if (string.Equals(reader.Name, sheet, StringComparison.Ordinal))
            {
                found = true;
                break;
            }
        }
        while (reader.NextResult());

        if (!found)
            throw new BaselineReadException($"Sheet not found: {sheet}");
        if (!reader.Read())
            throw new BaselineReadException($"Worksheet '{sheet}' has no header row.");

        var width = reader.FieldCount;
        var headers = new string?[width];
        for (var index = 0; index < width; index++)
        {
            if (!reader.IsDBNull(index) && reader.GetFieldType(index) == typeof(string))
                headers[index] = reader.GetString(index);
        }

        var mapped = ColumnSelection.Map(headers, columns, filterColumn, out var filterIndex);
        while (reader.Read())
        {
            var sourceRow = reader.Depth + 1;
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

    private static CellValue Read(IExcelDataReader reader, int ordinal)
    {
        if (ordinal >= reader.FieldCount || reader.IsDBNull(ordinal))
            return CellValue.Null;

        var type = reader.GetFieldType(ordinal);
        if (type == typeof(double))
        {
            var number = reader.GetDouble(ordinal);
            return NumericConversion.TryExactInt64(number, out var integer)
                ? CellValue.FromInt64(integer)
                : CellValue.FromFloat64(number);
        }

        if (type == typeof(string))
            return CellValue.FromText(reader.GetString(ordinal));
        if (type == typeof(bool))
            return CellValue.FromBoolean(reader.GetBoolean(ordinal));
        if (type == typeof(DateTime))
            throw new BaselineReadException("Unsupported date value.");
        if (type == typeof(int))
            return CellValue.FromInt64(reader.GetInt32(ordinal));

        throw new BaselineReadException($"Unsupported field type {type}.");
    }
}
