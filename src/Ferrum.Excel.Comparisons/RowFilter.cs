namespace Ferrum.Excel.Comparisons;

internal static class RowFilter
{
    public static bool Accepts(CellValue value, long minimum, string sheet, int sourceRow, int column)
    {
        if (value.Kind == CellKind.Null)
            return false;
        if (!value.IsNumeric)
        {
            throw new BaselineReadException(
                $"Non-numeric filter value at {sheet}!{PolicyWorkbook.ColumnLetter(column)}{sourceRow}.");
        }

        return value.AsDouble >= minimum;
    }
}
