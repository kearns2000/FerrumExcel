using System.Globalization;
using Ferrum.Excel.Comparisons;

namespace Ferrum.Excel.Tests;

public class SmallWorkbookTests
{
    [Theory]
    [MemberData(nameof(Readers))]
    public void Every_field_and_source_row_matches_for_five_rows(IWorksheetReader reader)
    {
        var shape = WorkbookShape.Standard(5);
        var path = Path.Combine(Path.GetTempPath(), "ferrum-small-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            PolicyWorkbook.Write(path, shape);
            var headers = PolicyExpectations.Headers(shape);
            var seen = 0;
            reader.Scan(path, shape.SheetName, headers, filterColumn: null, atLeast: null, (sourceRow, cells) =>
            {
                var n = seen + 1;
                Assert.Equal(n + 1, sourceRow);
                Assert.Equal(PolicyExpectations.PolicyId(n), cells[0].Text);
                Assert.Equal(n, int.Parse(cells[0].Text![1..], CultureInfo.InvariantCulture));
                Assert.Equal(PolicyExpectations.Region(n), cells[19].Text);
                Assert.Equal(PolicyExpectations.PremiumCents(n), cells[39].Int64);
                Assert.Equal(PolicyExpectations.EvenNumber(n, 2), cells[1].Int64);
                Assert.Equal(PolicyExpectations.GroupText(n, 3), cells[2].Text);
                seen++;
            });
            Assert.Equal(5, seen);
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    public static IEnumerable<object[]> Readers() =>
        WorksheetReaders.All.Select(reader => new object[] { reader });
}
