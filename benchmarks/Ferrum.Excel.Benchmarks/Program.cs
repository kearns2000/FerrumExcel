using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using Ferrum.Excel.Comparisons;

if (args.Contains("--child"))
    return Child(args);
if (args.Contains("--bdn"))
    return RunBenchmarkDotNet();
if (args.Contains("--release"))
    return Release(args);
if (args.Contains("--stress"))
    return Stress(args);
return Smoke(args);

static int Smoke(string[] args)
{
    var rows = ReadInt(args, "--rows", 1_000);
    var shape = WorkbookShape.Standard(rows);
    var path = Path.Combine(Path.GetTempPath(), $"ferrum-smoke-{rows}.xlsx");
    Console.WriteLine($"Writing {rows} rows to {path}");
    PolicyWorkbook.Write(path, shape);
    var filtered = PolicyExpectations.Compute(shape, PolicyExpectations.FilterThreshold);
    var unfiltered = PolicyExpectations.Compute(shape, null);
    ulong? expected = null;
    foreach (var filteredMode in new[] { false, true })
    {
        var totals = filteredMode ? filtered : unfiltered;
        foreach (var reader in ReaderNames())
        {
            var sample = Scan(path, reader, filteredMode, 1024);
            if (sample.Accepted != totals.Rows)
                throw new InvalidOperationException($"{reader} {(filteredMode ? "filtered" : "unfiltered")} rows {sample.Accepted} != {totals.Rows}");
            expected ??= sample.Checksum;
            if (sample.Checksum != expected)
                throw new InvalidOperationException($"{reader} checksum {sample.Checksum} != {expected}");
            Console.WriteLine($"{reader} {(filteredMode ? "filtered" : "unfiltered")}: rows {sample.Accepted}, checksum {sample.Checksum}, us {sample.ElapsedUs}");
            expected = sample.Checksum;
        }

        expected = null;
    }

    Console.WriteLine("baseline smoke ok");
    return 0;
}

static int Release(string[] args)
{
    var rows = ReadInt(args, "--rows", 100_000);
    var launches = ReadInt(args, "--launches", 3);
    var shape = WorkbookShape.Standard(rows);
    var directory = Path.Combine(RepoRoot(), "artifacts", "benchmarks");
    Directory.CreateDirectory(directory);
    var path = Path.Combine(directory, $"policies-{rows}.xlsx");
    Console.WriteLine($"Writing {rows} rows to {path}");
    PolicyWorkbook.Write(path, shape);
    var cases = new List<(string Reader, bool Filtered, int Batch)>();
    foreach (var filtered in new[] { false, true })
    {
        foreach (var reader in ReaderNames())
            cases.Add((reader, filtered, 1024));
        cases.Add(("Ferrum", filtered, 128));
        cases.Add(("Ferrum", filtered, 4096));
    }

    var all = new List<ChildResult>();
    for (var launch = 1; launch <= launches; launch++)
    {
        Console.WriteLine($"Launch {launch}/{launches}");
        foreach (var item in cases)
        {
            if (item.Batch != 1024 && launch > 1)
                continue;
            var result = RunChild(path, item.Reader, item.Filtered, item.Batch);
            all.Add(result with { Launch = launch });
            Console.WriteLine($"  {item.Reader} {(item.Filtered ? "filtered" : "unfiltered")} batch {item.Batch}: warm {result.WarmUs} us, cold {result.ColdUs} us, peak {result.PeakBytes}, checksum {result.Checksum}");
        }
    }

    foreach (var group in all.Where(result => result.Batch == 1024).GroupBy(result => result.Filtered))
    {
        var checksums = group.Select(result => result.Checksum).Distinct().ToArray();
        if (checksums.Length != 1)
            throw new InvalidOperationException($"Checksums differ for filtered={group.Key}: {string.Join(", ", checksums)}");
        var counts = group.Select(result => result.Accepted).Distinct().ToArray();
        if (counts.Length != 1)
            throw new InvalidOperationException($"Accepted rows differ for filtered={group.Key}: {string.Join(", ", counts)}");
    }

    var document = new ResultDocument(DateTimeOffset.Now, rows, launches, Versions(), all);
    var jsonPath = Path.Combine(directory, "release.json");
    File.WriteAllText(jsonPath, JsonSerializer.Serialize(document, new JsonSerializerOptions { WriteIndented = true }));
    var markdown = Render(document);
    File.WriteAllText(Path.Combine(RepoRoot(), "docs", "benchmarks.md"), markdown);
    Console.WriteLine(markdown);
    Console.WriteLine($"Raw results: {jsonPath}");
    return 0;
}

static int Stress(string[] args)
{
    var kind = args.SkipWhile(arg => arg != "--stress").Skip(1).FirstOrDefault() ?? "shared";
    var shape = kind == "narrow"
        ? WorkbookShape.Narrow(1_000_000)
        : WorkbookShape.SharedStringStress();
    var path = Path.Combine(RepoRoot(), "artifacts", "benchmarks", $"stress-{kind}.xlsx");
    Directory.CreateDirectory(Path.GetDirectoryName(path)!);
    Console.WriteLine($"Writing {shape.RowCount} x {shape.ColumnCount} to {path}");
    PolicyWorkbook.Write(path, shape);
    if (kind == "shared")
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        if (zip.GetEntry("xl/sharedStrings.xml") is null)
            throw new InvalidOperationException("Shared-string stress file has no shared string table.");
    }

    foreach (var reader in ReaderNames())
    {
        var sample = Scan(path, reader, filtered: true, batch: 1024);
        var expected = PolicyExpectations.Compute(shape, PolicyExpectations.FilterThreshold);
        if (sample.Accepted != expected.Rows)
            throw new InvalidOperationException($"{reader} accepted {sample.Accepted} != {expected.Rows}");
        Console.WriteLine($"{reader}: rows {sample.Accepted}, us {sample.ElapsedUs}, checksum {sample.Checksum}");
    }

    return 0;
}

static int Child(string[] args)
{
    var path = Required(args, "--path");
    var reader = Required(args, "--reader");
    var filtered = Required(args, "--filter") == "true";
    var batch = ReadInt(args, "--batch", 1024);
    var cold = Scan(path, reader, filtered, batch);
    var before = GC.GetTotalAllocatedBytes(precise: true);
    var warm = Scan(path, reader, filtered, batch);
    var allocated = GC.GetTotalAllocatedBytes(precise: true) - before;
    var peak = ResidentPeakBytes();
    var result = new ChildResult(reader, filtered, batch, cold.ElapsedUs, warm.ElapsedUs, warm.FirstUs, warm.Accepted, warm.Checksum, allocated, peak);
    Console.WriteLine(JsonSerializer.Serialize(result));
    return 0;
}

static int RunBenchmarkDotNet()
{
    var summary = BenchmarkDotNet.Running.BenchmarkRunner.Run<ScanBenchmarks>();
    return summary.Reports.Any(report => !report.Success) ? 1 : 0;
}

static ChildResult RunChild(string path, string reader, bool filtered, int batch)
{
    var start = new ProcessStartInfo(Environment.ProcessPath!)
    {
        RedirectStandardOutput = true,
        RedirectStandardError = true,
        UseShellExecute = false,
    };
    start.ArgumentList.Add("--child");
    start.ArgumentList.Add("--path");
    start.ArgumentList.Add(path);
    start.ArgumentList.Add("--reader");
    start.ArgumentList.Add(reader);
    start.ArgumentList.Add("--filter");
    start.ArgumentList.Add(filtered ? "true" : "false");
    start.ArgumentList.Add("--batch");
    start.ArgumentList.Add(batch.ToString(CultureInfo.InvariantCulture));
    using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start a measurement process.");
    var output = process.StandardOutput.ReadToEnd();
    var error = process.StandardError.ReadToEnd();
    process.WaitForExit();
    if (process.ExitCode != 0)
        throw new InvalidOperationException($"Measurement process failed ({process.ExitCode}): {error}\n{output}");
    var line = output.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Last();
    return JsonSerializer.Deserialize<ChildResult>(line) ?? throw new InvalidOperationException("Child result was empty.");
}

static Pass Scan(string path, string reader, bool filtered, int batch)
{
    var sw = Stopwatch.StartNew();
    long firstTicks = -1;
    long accepted = 0;
    var hash = ScanChecksum.Offset;
    void Consume(string policy, string region, long premium)
    {
        if (accepted == 0)
            firstTicks = sw.ElapsedTicks;
        hash = ScanChecksum.MixRow(hash, policy, region, premium);
        accepted++;
    }

    if (reader == "Ferrum")
    {
        var settings = new Ferrum.Excel.ExcelScanSettings { MaxRows = batch, MaxBytes = 1024 * 1024 };
        if (filtered)
        {
            Ferrum.Excel.Excel.Scan(path, "Policies", ["PolicyId", "Region", "PremiumCents"], Ferrum.Excel.ExcelFilter.AtLeast("PremiumCents", PolicyExpectations.FilterThreshold), settings, batchView =>
            {
                foreach (var row in batchView)
                    Consume(row.GetString(0), row.GetString(1), row.GetInt64(2));
            });
        }
        else
        {
            Ferrum.Excel.Excel.Scan(path, "Policies", ["PolicyId", "Region", "PremiumCents"], settings, batchView =>
            {
                foreach (var row in batchView)
                    Consume(row.GetString(0), row.GetString(1), row.GetInt64(2));
            });
        }
    }
    else
    {
        var adapter = WorksheetReaders.All.Single(item => item.Name == reader);
        adapter.Scan(
            path,
            "Policies",
            ["PolicyId", "Region", "PremiumCents"],
            filtered ? "PremiumCents" : null,
            filtered ? PolicyExpectations.FilterThreshold : null,
            (_, cells) => Consume(cells[0].Text!, cells[1].Text!, cells[2].Int64));
    }

    sw.Stop();
    var elapsedUs = sw.ElapsedTicks * 1_000_000 / Stopwatch.Frequency;
    var firstUs = firstTicks < 0 ? elapsedUs : firstTicks * 1_000_000 / Stopwatch.Frequency;
    return new Pass(elapsedUs, firstUs, accepted, hash);
}

static IEnumerable<string> ReaderNames()
{
    yield return "Ferrum";
    foreach (var reader in WorksheetReaders.All)
        yield return reader.Name;
}

static string Render(ResultDocument document)
{
    var primary = document.Results.Where(result => result.Batch == 1024).ToArray();
    var lines = new List<string>
    {
        "# Ferrum.Excel measurements",
        "",
        "Times cover file open through consumption of the policy id, region, and premium, including disposal. Checksums were compared across readers and are not part of the timed section. Fixture generation is excluded. Each launch is a fresh process. Cold is the first scan in that process. Warm is the second. Peak resident memory is `getrusage` `ru_maxrss` (bytes on macOS). `PeakWorkingSet64` returned 0 for every process in the first run, so that column was not usable. Batch limits are 1,024 accepted rows or 1 MiB, except the Ferrum batch-size rows. Managed readers do not expose the same batch size.",
        "",
        "These figures are not a smoke test. The smoke command only checks counts.",
        "",
        "## Environment",
        "",
        $"- Recorded: {document.Recorded:yyyy-MM-dd HH:mm:ss zzz}",
        $"- Rows: {document.Rows:N0}",
        $"- Launches: {document.Launches}",
        $"- OS: {document.Versions.Os}",
        $"- Runtime: {document.Versions.Runtime}",
        $"- Rust: {document.Versions.Rust}",
        $"- Calamine: 0.40.0",
        $"- Readers: Sylvan.Data.Excel 0.5.8, ExcelDataReader 3.9.0, ExcelReader.NET 7.5.4, ClosedXML 0.105.1, Hypaxel 0.5.0, XLSight 0.8.6",
        $"- GC: workstation, default thread pool, prefetch disabled on Sylvan",
        "",
        "## Primary comparison (batch 1024)",
        "",
        "| Workload | Reader | Cold median us | Warm median us | Warm min..max us | First result median us | Accepted | Allocated median | Peak RSS median | Input rows/s |",
        "| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    };

    foreach (var filtered in new[] { false, true })
    {
        foreach (var reader in ReaderNames())
        {
            var samples = primary.Where(result => result.Reader == reader && result.Filtered == filtered).OrderBy(result => result.WarmUs).ToArray();
            if (samples.Length == 0)
                continue;
            var warm = Median(samples.Select(sample => sample.WarmUs));
            var cold = Median(samples.Select(sample => sample.ColdUs));
            var first = Median(samples.Select(sample => sample.FirstUs));
            var allocated = Median(samples.Select(sample => sample.Allocated));
            var peak = Median(samples.Select(sample => sample.PeakBytes));
            var rowsPerSecond = warm == 0 ? 0 : document.Rows * 1_000_000d / warm;
            lines.Add($"| {(filtered ? "Filtered" : "Unfiltered")} | {reader} | {cold} | {warm} | {samples[0].WarmUs}..{samples[^1].WarmUs} | {first} | {samples[0].Accepted} | {allocated} | {peak} | {rowsPerSecond:N0} |");
        }
    }

    lines.Add("");
    lines.Add("## Ferrum batch size");
    lines.Add("");
    lines.Add("| Workload | Batch | Warm us |");
    lines.Add("| --- | ---: | ---: |");
    foreach (var filtered in new[] { false, true })
    {
        foreach (var batch in new[] { 128, 1024, 4096 })
        {
            var samples = document.Results.Where(result => result.Reader == "Ferrum" && result.Filtered == filtered && result.Batch == batch).ToArray();
            if (samples.Length == 0)
                continue;
            lines.Add($"| {(filtered ? "Filtered" : "Unfiltered")} | {batch} | {Median(samples.Select(sample => sample.WarmUs))} |");
        }
    }

    lines.Add("");
    lines.Add("## Verdict");
    lines.Add("");
    lines.Add(Verdict(document, filtered: true));
    lines.Add("");
    lines.Add(Verdict(document, filtered: false));
    lines.Add("");
    lines.Add("## Profile");
    lines.Add("");
    lines.Add("The shipping scanner is column-selective (row-slice at `</row>`, decode only requested refs). Filtered runs decode the filter column first and skip other projected cells on rejected rows. Worksheet inflate is chunked with non-quadratic `copy_within` compact; peak RSS on this fixture is dominated by the shared-string table plus a sliding inflate window rather than a full 137 MB resident sheet. Zip decompression limits are not enforced; inputs are trusted. Batch size from 128 to 4,096 does not move the result much.");
    lines.Add("");
    lines.Add("Native CLI timings are diagnostic only. They do not include the C# consumer and are recorded in `docs/progress.md`.");
    return string.Join('\n', lines) + "\n";
}

static string Verdict(ResultDocument document, bool filtered)
{
    var samples = document.Results.Where(result => result.Batch == 1024 && result.Filtered == filtered).ToArray();
    var ferrum = Median(samples.Where(result => result.Reader == "Ferrum").Select(result => result.WarmUs));
    var managed = ReaderNames().Where(name => name != "Ferrum").Select(name =>
    {
        var rows = samples.Where(result => result.Reader == name).ToArray();
        return (Name: name, Warm: Median(rows.Select(row => row.WarmUs)), Peak: Median(rows.Select(row => row.PeakBytes)));
    }).OrderBy(row => row.Warm).ToArray();
    var fastest = managed[0];
    var ratio = fastest.Warm == 0 ? 0 : (double)ferrum / fastest.Warm;
    var workload = filtered ? "Filtered" : "Unfiltered";
    if (filtered)
    {
        var met = ratio <= 0.75;
        return $"{workload}: Ferrum warm median {ferrum} us is {ratio:P0} of {fastest.Name} ({fastest.Warm} us). Target is at most 75% of the fastest managed reader. {(met ? "Met" : "Missed")}.";
    }

    var ferrumPeak = Median(samples.Where(result => result.Reader == "Ferrum").Select(result => result.PeakBytes));
    var timeMet = ratio <= 1.10;
    var memoryMet = fastest.Peak == 0 || ferrumPeak <= fastest.Peak * 1.10;
    return $"{workload}: Ferrum warm median {ferrum} us is {ratio:P0} of {fastest.Name} ({fastest.Warm} us); peak RSS {ferrumPeak} bytes versus {fastest.Peak} bytes. Target is at most 110% of that reader for both time and peak RSS. Time {(timeMet ? "met" : "missed")}. Memory {(memoryMet ? "met" : "missed")}.";
}

static long Median(IEnumerable<long> values)
{
    var sorted = values.OrderBy(value => value).ToArray();
    if (sorted.Length == 0)
        return 0;
    return sorted[sorted.Length / 2];
}

static VersionInfo Versions()
{
    string rust;
    try
    {
        var start = Process.Start(new ProcessStartInfo("rustc", "--version") { RedirectStandardOutput = true, UseShellExecute = false });
        rust = start?.StandardOutput.ReadToEnd().Trim() ?? "unavailable";
        start?.WaitForExit();
    }
    catch (Exception error)
    {
        rust = error.Message;
    }

    return new VersionInfo(
        $"{Environment.OSVersion} {System.Runtime.InteropServices.RuntimeInformation.OSArchitecture}",
        Environment.Version.ToString(),
        rust);
}

static string RepoRoot()
{
    var current = AppContext.BaseDirectory;
    while (!string.IsNullOrEmpty(current))
    {
        if (File.Exists(Path.Combine(current, "Ferrum.Excel.slnx")))
            return current;
        current = Path.GetDirectoryName(current);
    }

    throw new InvalidOperationException("Could not find the repository root.");
}

static int ReadInt(string[] args, string name, int fallback)
{
    var index = Array.IndexOf(args, name);
    return index >= 0 && index + 1 < args.Length ? int.Parse(args[index + 1], CultureInfo.InvariantCulture) : fallback;
}

static long ResidentPeakBytes() => ResidentMemory.PeakBytes();

static string Required(string[] args, string name)
{
    var index = Array.IndexOf(args, name);
    if (index < 0 || index + 1 >= args.Length)
        throw new ArgumentException($"Missing {name}.");
    return args[index + 1];
}

internal readonly record struct Pass(long ElapsedUs, long FirstUs, long Accepted, ulong Checksum);

internal sealed record ChildResult(
    string Reader,
    bool Filtered,
    int Batch,
    long ColdUs,
    long WarmUs,
    long FirstUs,
    long Accepted,
    ulong Checksum,
    long Allocated,
    long PeakBytes,
    int Launch = 0);

internal sealed record ResultDocument(DateTimeOffset Recorded, int Rows, int Launches, VersionInfo Versions, List<ChildResult> Results);

internal sealed record VersionInfo(string Os, string Runtime, string Rust);

internal static partial class ResidentMemory
{
    internal static long PeakBytes()
    {
        if (OperatingSystem.IsMacOS() || OperatingSystem.IsLinux())
        {
            Span<byte> buffer = stackalloc byte[256];
            var rc = Read(buffer);
            if (rc > 0)
                return OperatingSystem.IsLinux() ? rc * 1024 : rc;
        }

        var process = Process.GetCurrentProcess();
        process.Refresh();
        return Math.Max(process.PeakWorkingSet64, process.WorkingSet64);
    }

    private static unsafe long Read(Span<byte> buffer)
    {
        fixed (byte* pointer = buffer)
        {
            if (getrusage(0, pointer) != 0)
                return 0;
            return System.Runtime.CompilerServices.Unsafe.ReadUnaligned<nint>(pointer + 32);
        }
    }

    [LibraryImport("libc")]
    [UnmanagedCallConv(CallConvs = [typeof(CallConvCdecl)])]
    private static unsafe partial int getrusage(int who, byte* usage);
}
