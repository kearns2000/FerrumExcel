using Ferrum.Excel;

if (args.Length != 1)
{
    Console.Error.WriteLine("usage: Ferrum.Excel.Sample <policies.xlsx>");
    return 2;
}

long count = 0;
long totalCents = 0;

Excel.Scan(
    path: args[0],
    sheet: "Policies",
    columns: ["PolicyId", "Region", "PremiumCents"],
    filter: ExcelFilter.AtLeast("PremiumCents", 100_000),
    onBatch: batch =>
    {
        foreach (var row in batch)
        {
            count++;
            totalCents += row.GetInt64(2);
        }
    });

Console.WriteLine($"{count} policies, {totalCents} cents");
return 0;
