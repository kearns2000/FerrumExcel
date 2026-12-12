using Ferrum.Excel.Comparisons;

namespace Ferrum.Excel.Tests;

public class ExpectationTests
{
    [Fact]
    public void Unfiltered_totals_match_the_specification()
    {
        var totals = PolicyExpectations.Compute(WorkbookShape.Standard(), atLeast: null);
        Assert.Equal(PolicyExpectations.UnfilteredRows, totals.Rows);
        Assert.Equal(PolicyExpectations.UnfilteredRowsPerRegion, totals.Ie);
        Assert.Equal(PolicyExpectations.UnfilteredRowsPerRegion, totals.Gb);
        Assert.Equal(PolicyExpectations.UnfilteredRowsPerRegion, totals.Fr);
        Assert.Equal(PolicyExpectations.UnfilteredRowsPerRegion, totals.De);
        Assert.Equal(PolicyExpectations.UnfilteredSumCents, totals.SumCents);
        Assert.Equal(PolicyExpectations.UnfilteredFirst, totals.FirstPolicy);
        Assert.Equal(PolicyExpectations.UnfilteredLast, totals.LastPolicy);
    }

    [Fact]
    public void Filtered_totals_match_the_specification()
    {
        var totals = PolicyExpectations.Compute(WorkbookShape.Standard(), PolicyExpectations.FilterThreshold);
        Assert.Equal(PolicyExpectations.FilteredRows, totals.Rows);
        Assert.Equal(PolicyExpectations.FilteredRowsPerRegion, totals.Ie);
        Assert.Equal(PolicyExpectations.FilteredRowsPerRegion, totals.Gb);
        Assert.Equal(PolicyExpectations.FilteredRowsPerRegion, totals.Fr);
        Assert.Equal(PolicyExpectations.FilteredRowsPerRegion, totals.De);
        Assert.Equal(PolicyExpectations.FilteredSumCents, totals.SumCents);
        Assert.Equal(PolicyExpectations.FilteredFirst, totals.FirstPolicy);
        Assert.Equal(PolicyExpectations.FilteredLast, totals.LastPolicy);
    }

    [Theory]
    [InlineData(1, "P000001", "GB", 10_100)]
    [InlineData(900, "P000900", "IE", 100_000)]
    [InlineData(99999, "P099999", "DE", 109_900)]
    [InlineData(100000, "P100000", "IE", 10_000)]
    public void Formulas_match_published_rows(int n, string policy, string region, long premium)
    {
        Assert.Equal(policy, PolicyExpectations.PolicyId(n));
        Assert.Equal(region, PolicyExpectations.Region(n));
        Assert.Equal(premium, PolicyExpectations.PremiumCents(n));
        Assert.Equal("Field02", PolicyExpectations.Header(2, WorkbookShape.Standard()));
        Assert.Equal(n + 2L, PolicyExpectations.EvenNumber(n, 2));
        Assert.Equal($"Group-{(n + 3) % 50}", PolicyExpectations.GroupText(n, 3));
    }
}
