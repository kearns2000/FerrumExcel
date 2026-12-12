using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Diagnosers;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Order;
using BenchmarkDotNet.Toolchains.InProcess.NoEmit;
using Ferrum.Excel.Comparisons;

[Config(typeof(ScanBenchmarks.ShortConfig))]
[Orderer(SummaryOrderPolicy.FastestToSlowest)]
public class ScanBenchmarks
{
    private string _path = "";

    [ParamsSource(nameof(Readers))]
    public string Reader { get; set; } = "Ferrum";

    [Params(false, true)]
    public bool Filtered { get; set; }

    public static IEnumerable<string> Readers()
    {
        yield return "Ferrum";
        foreach (var reader in WorksheetReaders.All)
            yield return reader.Name;
    }

    [GlobalSetup]
    public void Setup()
    {
        var directory = Path.Combine(Path.GetTempPath(), "ferrum-bdn");
        Directory.CreateDirectory(directory);
        _path = Path.Combine(directory, "policies-100000.xlsx");
        if (!File.Exists(_path))
            PolicyWorkbook.Write(_path, WorkbookShape.Standard());
    }

    [Benchmark]
    public ulong Consume()
    {
        var hash = ScanChecksum.Offset;
        if (Reader == "Ferrum")
        {
            var settings = new Ferrum.Excel.ExcelScanSettings();
            if (Filtered)
            {
                Ferrum.Excel.Excel.Scan(_path, "Policies", ["PolicyId", "Region", "PremiumCents"], Ferrum.Excel.ExcelFilter.AtLeast("PremiumCents", 100_000), settings, batch =>
                {
                    foreach (var row in batch)
                        hash = ScanChecksum.MixRow(hash, row.GetString(0), row.GetString(1), row.GetInt64(2));
                });
            }
            else
            {
                Ferrum.Excel.Excel.Scan(_path, "Policies", ["PolicyId", "Region", "PremiumCents"], settings, batch =>
                {
                    foreach (var row in batch)
                        hash = ScanChecksum.MixRow(hash, row.GetString(0), row.GetString(1), row.GetInt64(2));
                });
            }
        }
        else
        {
            var adapter = WorksheetReaders.All.Single(item => item.Name == Reader);
            adapter.Scan(
                _path,
                "Policies",
                ["PolicyId", "Region", "PremiumCents"],
                Filtered ? "PremiumCents" : null,
                Filtered ? 100_000 : null,
                (_, cells) => hash = ScanChecksum.MixRow(hash, cells[0].Text!, cells[1].Text!, cells[2].Int64));
        }

        return hash;
    }

    public sealed class ShortConfig : ManualConfig
    {
        public ShortConfig()
        {
            AddJob(Job.Default
                .WithToolchain(InProcessNoEmitToolchain.Instance)
                .WithWarmupCount(1)
                .WithIterationCount(1)
                .WithLaunchCount(1)
                .WithId("primary"));
            AddDiagnoser(MemoryDiagnoser.Default);
        }
    }
}
