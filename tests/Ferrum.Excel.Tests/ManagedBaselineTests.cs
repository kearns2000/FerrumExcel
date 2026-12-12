using System.Globalization;
using System.IO.Compression;
using Ferrum.Excel.Comparisons;

namespace Ferrum.Excel.Tests;

[CollectionDefinition(Name)]
public sealed class PolicyCollection : ICollectionFixture<PolicyFileFixture>
{
    public const string Name = "policies";
}

public sealed class PolicyFileFixture : IDisposable
{
    public PolicyFileFixture()
    {
        Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ferrum-policies-" + Guid.NewGuid().ToString("N") + ".xlsx");
        Shape = WorkbookShape.Standard();
        PolicyWorkbook.Write(Path, Shape);
    }

    public string Path { get; }

    public WorkbookShape Shape { get; }

    public void Dispose()
    {
        if (File.Exists(Path))
            File.Delete(Path);
    }
}

[Collection(PolicyCollection.Name)]
public class ManagedBaselineTests(PolicyFileFixture fixture)
{
    public static IEnumerable<object[]> Readers() =>
        WorksheetReaders.All.Select(reader => new object[] { reader });

    [Fact]
    public void Fixture_uses_the_shared_string_table()
    {
        using var zip = ZipFile.OpenRead(fixture.Path);
        Assert.NotNull(zip.GetEntry("xl/sharedStrings.xml"));
        var sheet = zip.GetEntry("xl/worksheets/sheet1.xml");
        Assert.NotNull(sheet);
        using var reader = new StreamReader(sheet.Open());
        var head = new char[4096];
        var read = reader.Read(head, 0, head.Length);
        Assert.Contains("t=\"s\"", new string(head, 0, read), StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(Readers))]
    public void Unfiltered_scan_matches_every_field(IWorksheetReader reader) =>
        AssertWorkbook(reader, atLeast: null);

    [Theory]
    [MemberData(nameof(Readers))]
    public void Filtered_scan_matches_every_field(IWorksheetReader reader) =>
        AssertWorkbook(reader, PolicyExpectations.FilterThreshold);

    private void AssertWorkbook(IWorksheetReader reader, long? atLeast)
    {
        var shape = fixture.Shape;
        var headers = PolicyExpectations.Headers(shape);
        var totals = PolicyExpectations.Compute(shape, atLeast);
        long rows = 0;
        long sum = 0;
        var regions = new long[4];
        string? first = null;
        string? last = null;
        var expected = 1;

        reader.Scan(fixture.Path, shape.SheetName, headers, atLeast is null ? null : "PremiumCents", atLeast, (sourceRow, cells) =>
        {
            expected = Advance(expected, shape.RowCount, atLeast);
            Assert.InRange(expected, 1, shape.RowCount);
            Assert.Equal(expected + 1, sourceRow);
            Assert.Equal(headers.Length, cells.Count);
            for (var column = 1; column <= headers.Length; column++)
                AssertCell(expected, column, cells[column - 1], shape);

            var premium = cells[shape.PremiumColumn - 1];
            Assert.Equal(CellKind.Int64, premium.Kind);
            rows++;
            sum += premium.Int64;
            regions[expected % 4]++;
            var policy = cells[shape.PolicyColumn - 1].Text;
            first ??= policy;
            last = policy;
            expected++;
        });

        expected = Advance(expected, shape.RowCount, atLeast);
        Assert.Equal(shape.RowCount + 1, expected);
        Assert.Equal(totals.Rows, rows);
        Assert.Equal(totals.SumCents, sum);
        Assert.Equal(totals.Ie, regions[0]);
        Assert.Equal(totals.Gb, regions[1]);
        Assert.Equal(totals.Fr, regions[2]);
        Assert.Equal(totals.De, regions[3]);
        Assert.Equal(totals.FirstPolicy, first);
        Assert.Equal(totals.LastPolicy, last);
    }

    private static int Advance(int n, int rowCount, long? atLeast)
    {
        if (atLeast is not { } minimum)
            return n;
        while (n <= rowCount && PolicyExpectations.PremiumCents(n) < minimum)
            n++;
        return n;
    }

    private static void AssertCell(int n, int column, CellValue actual, WorkbookShape shape)
    {
        switch (shape.Kind(column))
        {
            case ColumnKind.PolicyId:
                Assert.Equal(CellKind.Text, actual.Kind);
                Assert.Equal(PolicyExpectations.PolicyId(n), actual.Text);
                Assert.Equal(n, int.Parse(actual.Text![1..], CultureInfo.InvariantCulture));
                break;
            case ColumnKind.Region:
                Assert.Equal(PolicyExpectations.Region(n), actual.Text);
                break;
            case ColumnKind.Premium:
                Assert.Equal(PolicyExpectations.PremiumCents(n), actual.Int64);
                break;
            case ColumnKind.EvenNumber:
                Assert.Equal(CellKind.Int64, actual.Kind);
                Assert.Equal(PolicyExpectations.EvenNumber(n, column), actual.Int64);
                break;
            case ColumnKind.GroupText:
                Assert.Equal(PolicyExpectations.GroupText(n, column), actual.Text);
                break;
            default:
                throw new InvalidOperationException(shape.Kind(column).ToString());
        }
    }
}
