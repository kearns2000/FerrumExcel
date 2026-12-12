using System.Globalization;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Values defined by the policies workbook specification. Totals are computed from those
/// formulas with 64-bit arithmetic, then compared with the published constants.
/// </summary>
public static class PolicyExpectations
{
    public static readonly string[] Regions = ["IE", "GB", "FR", "DE"];

    public const int StandardColumns = 40;
    public const int StandardRows = 100_000;
    public const int PolicyColumn = 1;
    public const int RegionColumn = 20;
    public const int PremiumColumn = 40;
    public const long FilterThreshold = 100_000;

    public const long UnfilteredRows = 100_000;
    public const long UnfilteredRowsPerRegion = 25_000;
    public const long UnfilteredSumCents = 5_995_000_000;
    public const string UnfilteredFirst = "P000001";
    public const string UnfilteredLast = "P100000";

    public const long FilteredRows = 10_000;
    public const long FilteredRowsPerRegion = 2_500;
    public const long FilteredSumCents = 1_049_500_000;
    public const string FilteredFirst = "P000900";
    public const string FilteredLast = "P099999";

    public static string PolicyId(int n) =>
        string.Create(CultureInfo.InvariantCulture, $"P{n:D6}");

    public static string Region(int n) => Regions[n % 4];

    public static long PremiumCents(int n) => 10_000L + 100L * (n % 1_000);

    public static string Header(int column, WorkbookShape shape)
    {
        if (column == shape.PolicyColumn) return "PolicyId";
        if (column == shape.RegionColumn) return "Region";
        if (column == shape.PremiumColumn) return "PremiumCents";
        return string.Create(CultureInfo.InvariantCulture, $"Field{column:D2}");
    }

    public static string[] Headers(WorkbookShape shape)
    {
        var headers = new string[shape.ColumnCount];
        for (var column = 1; column <= shape.ColumnCount; column++)
            headers[column - 1] = Header(column, shape);
        return headers;
    }

    public static string GroupText(int n, int column) =>
        string.Create(CultureInfo.InvariantCulture, $"Group-{(n + column) % 50}");

    public static long EvenNumber(int n, int column) => n + (long)column;

    public static string UniqueText(int n, int column) =>
        string.Create(CultureInfo.InvariantCulture, $"U{n:D6}C{column:D2}");

    public static PolicyTotals Compute(WorkbookShape shape, long? atLeast)
    {
        long rows = 0;
        long sum = 0;
        var regionCounts = new long[4];
        string? first = null;
        string? last = null;
        for (var n = 1; n <= shape.RowCount; n++)
        {
            var premium = PremiumCents(n);
            if (atLeast is { } minimum && premium < minimum)
                continue;
            rows++;
            sum += premium;
            regionCounts[n % 4]++;
            var id = PolicyId(n);
            first ??= id;
            last = id;
        }

        return new PolicyTotals(rows, sum, regionCounts[0], regionCounts[1], regionCounts[2], regionCounts[3], first, last);
    }
}

public readonly record struct PolicyTotals(
    long Rows,
    long SumCents,
    long Ie,
    long Gb,
    long Fr,
    long De,
    string? FirstPolicy,
    string? LastPolicy);
