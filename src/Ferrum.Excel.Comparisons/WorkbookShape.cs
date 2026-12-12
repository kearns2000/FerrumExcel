namespace Ferrum.Excel.Comparisons;

public enum ColumnKind
{
    PolicyId,
    Region,
    Premium,
    EvenNumber,
    GroupText,
    UniqueText,
}

/// <summary>
/// Column layout for a generated policies workbook.
/// </summary>
public sealed record WorkbookShape(
    int ColumnCount,
    int PolicyColumn,
    int RegionColumn,
    int PremiumColumn,
    int RowCount,
    bool UniqueUnusedStrings,
    string SheetName = "Policies")
{
    public static WorkbookShape Standard(int rowCount = PolicyExpectations.StandardRows) =>
        new(PolicyExpectations.StandardColumns, PolicyExpectations.PolicyColumn, PolicyExpectations.RegionColumn, PolicyExpectations.PremiumColumn, rowCount, UniqueUnusedStrings: false);

    /// <summary>Eight columns with the selected fields in A, D and H.</summary>
    public static WorkbookShape Narrow(int rowCount) =>
        new(8, PolicyColumn: 1, RegionColumn: 4, PremiumColumn: 8, rowCount, UniqueUnusedStrings: false);

    /// <summary>Standard width, with a distinct shared string in every unused cell.</summary>
    public static WorkbookShape SharedStringStress(int rowCount = PolicyExpectations.StandardRows) =>
        new(PolicyExpectations.StandardColumns, PolicyExpectations.PolicyColumn, PolicyExpectations.RegionColumn, PolicyExpectations.PremiumColumn, rowCount, UniqueUnusedStrings: true);

    public ColumnKind Kind(int column)
    {
        if (column == PolicyColumn) return ColumnKind.PolicyId;
        if (column == RegionColumn) return ColumnKind.Region;
        if (column == PremiumColumn) return ColumnKind.Premium;
        if (UniqueUnusedStrings) return ColumnKind.UniqueText;
        return column % 2 == 0 ? ColumnKind.EvenNumber : ColumnKind.GroupText;
    }
}
