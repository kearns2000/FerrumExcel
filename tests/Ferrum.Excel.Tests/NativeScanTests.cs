using System.Runtime.InteropServices;
using Ferrum.Excel.Comparisons;

namespace Ferrum.Excel.Tests;

public class NativeScanTests
{
    private static void ExpectTypeError(ExcelRow row, int column)
    {
        var failed = false;
        try
        {
            row.GetInt64(column);
        }
        catch (InvalidOperationException)
        {
            failed = true;
        }

        Assert.True(failed);
    }

    [Fact]
    public void Abi_layout_matches_the_native_library()
    {
        var native = Excel.ReadAbiLayout();
        Assert.Equal(1u, native.AbiVersion);
        Assert.Equal(32u, native.CellSize);
        Assert.Equal(8u, native.CellAlign);
        Assert.Equal(0u, native.CellOffInt);
        Assert.Equal(8u, native.CellOffFloat);
        Assert.Equal(16u, native.CellOffStrOff);
        Assert.Equal(20u, native.CellOffStrLen);
        Assert.Equal(24u, native.CellOffTy);
        Assert.Equal(25u, native.CellOffBool);
        Assert.Equal(40u, native.BatchSize);
        Assert.Equal(8u, native.BatchOffSourceRows);
        Assert.Equal(16u, native.BatchOffCells);
        Assert.Equal(24u, native.BatchOffUtf8);
        Assert.Equal(32u, native.BatchOffUtf8Len);
        Assert.Equal(120u, native.RequestSize);
        Assert.Equal(16u, native.ErrorSize);
        Assert.Equal(16u, native.SpanSize);
        Assert.Equal((uint)IntPtr.Size, native.PointerSize);
        unsafe
        {
            Assert.Equal(native.CellSize, (uint)sizeof(FerrumCell));
            Assert.Equal(native.BatchSize, (uint)sizeof(FerrumBatchView));
            Assert.Equal(native.RequestSize, (uint)sizeof(FerrumScanRequest));
            Assert.Equal(native.ErrorSize, (uint)sizeof(FerrumErrorInfo));
            Assert.Equal(native.SpanSize, (uint)sizeof(FerrumByteSpan));
        }

        Assert.Equal(0, Marshal.OffsetOf<FerrumCell>(nameof(FerrumCell.IntValue)).ToInt32());
        Assert.Equal(8, Marshal.OffsetOf<FerrumCell>(nameof(FerrumCell.FloatValue)).ToInt32());
        Assert.Equal(24, Marshal.OffsetOf<FerrumCell>(nameof(FerrumCell.Ty)).ToInt32());
        Assert.Equal(96, Marshal.OffsetOf<FerrumScanRequest>(nameof(FerrumScanRequest.Callback)).ToInt32());
        Assert.Equal(112, Marshal.OffsetOf<FerrumScanRequest>(nameof(FerrumScanRequest.Cancel)).ToInt32());
    }

    [Fact]
    public void Projects_reordered_columns_and_skips_empty_rows()
    {
        var path = TinyWorkbook.Write("reorder", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "Name"), TinyWorkbook.Text(2, "Amount")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "a"), TinyWorkbook.Number(2, 10)),
            TinyWorkbook.Row(3),
            TinyWorkbook.Row(4, TinyWorkbook.Text(0, "b"), TinyWorkbook.Number(2, 3)),
        ]);
        var seen = new List<(int Row, long Amount, string Name)>();
        Excel.Scan(path, "Data", ["Amount", "Name"], batch =>
        {
            Assert.NotEqual(0, batch.RowCount);
            foreach (var row in batch)
                seen.Add((row.SourceRow, row.GetInt64(0), row.GetString(1)));
        });
        Assert.Equal([(2, 10L, "a"), (4, 3L, "b")], seen);
    }

    [Fact]
    public void Blank_middle_cell_is_null()
    {
        var path = TinyWorkbook.Write("sparse", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "A"), TinyWorkbook.Text(1, "B"), TinyWorkbook.Text(2, "C")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "left"), TinyWorkbook.Text(2, "right")),
            TinyWorkbook.Row(3, TinyWorkbook.Text(1, "")),
            TinyWorkbook.Row(5, TinyWorkbook.Shared(0, "z"), TinyWorkbook.Shared(1, "y"), TinyWorkbook.Text(2, "x")),
        ]);
        var rows = new List<(int Source, bool MidNull, string? Left)>();
        Excel.Scan(path, "Data", ["A", "B", "C"], batch =>
        {
            foreach (var row in batch)
                rows.Add((row.SourceRow, row.IsNull(1), row.IsNull(0) ? null : row.GetString(0)));
        });
        Assert.Equal(2, rows.Count);
        Assert.Equal(2, rows[0].Source);
        Assert.True(rows[0].MidNull);
        Assert.Equal("left", rows[0].Left);
        Assert.Equal("z", rows[1].Left);
    }

    [Fact]
    public void Unicode_inline_and_shared_strings_round_trip()
    {
        const string inline = "héllo 🌱";
        const string shared = "政策";
        var path = TinyWorkbook.Write("unicode", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "Inline"), TinyWorkbook.Text(1, "Shared")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, inline), TinyWorkbook.Shared(1, shared)),
        ]);
        string? left = null;
        string? right = null;
        Excel.Scan(path, "Data", ["Inline", "Shared"], batch =>
        {
            var row = batch[0];
            left = row.GetString(0);
            right = row.GetString(1);
            Assert.Equal(inline, System.Text.Encoding.UTF8.GetString(row.GetUtf8(0)));
        });
        Assert.Equal(inline, left);
        Assert.Equal(shared, right);
    }

    [Fact]
    public void Leading_zeroes_stay_text_and_numbers_keep_their_kinds()
    {
        var path = TinyWorkbook.Write("kinds", "Data",
        [
            TinyWorkbook.Row(1,
                TinyWorkbook.Text(0, "Id"),
                TinyWorkbook.Text(1, "Flag"),
                TinyWorkbook.Text(2, "Whole"),
                TinyWorkbook.Text(3, "Fraction"),
                TinyWorkbook.Text(4, "Edge"),
                TinyWorkbook.Text(5, "Beyond")),
            TinyWorkbook.Row(2,
                TinyWorkbook.Text(0, "00100"),
                TinyWorkbook.Bool(1, true),
                TinyWorkbook.Number(2, 42),
                TinyWorkbook.Number(3, 1.5),
                TinyWorkbook.Number(4, 9007199254740992d),
                TinyWorkbook.Number(5, 9007199254740994d)),
        ]);
        Excel.Scan(path, "Data", ["Id", "Flag", "Whole", "Fraction", "Edge", "Beyond"], batch =>
        {
            var row = batch[0];
            Assert.Equal("00100", row.GetString(0));
            ExpectTypeError(row, 0);
            Assert.True(row.GetBoolean(1));
            Assert.Equal(42L, row.GetInt64(2));
            Assert.Equal(42d, row.GetDouble(2));
            Assert.Equal(1.5d, row.GetDouble(3));
            ExpectTypeError(row, 3);
            Assert.Equal(ExcelCellKind.Int64, row.Kind(4));
            Assert.Equal(9007199254740992L, row.GetInt64(4));
            Assert.Equal(ExcelCellKind.Float64, row.Kind(5));
            Assert.Equal(9007199254740994d, row.GetDouble(5));
        });
    }

    [Fact]
    public void Filter_keeps_values_at_and_above_the_threshold_and_rejects_blanks()
    {
        var path = TinyWorkbook.Write("filter", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "Name"), TinyWorkbook.Text(1, "Amount")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "low"), TinyWorkbook.Number(1, 5)),
            TinyWorkbook.Row(3, TinyWorkbook.Text(0, "high"), TinyWorkbook.Number(1, 20)),
            TinyWorkbook.Row(4, TinyWorkbook.Text(0, "blank")),
            TinyWorkbook.Row(5, TinyWorkbook.Text(0, "edge"), TinyWorkbook.Number(1, 10)),
        ]);
        var names = new List<string>();
        Excel.Scan(path, "Data", ["Name"], ExcelFilter.AtLeast("Amount", 10), batch =>
        {
            foreach (var row in batch)
                names.Add(row.GetString(0));
        });
        Assert.Equal(["high", "edge"], names);
    }

    [Fact]
    public void Non_numeric_filter_reports_the_cell()
    {
        var path = TinyWorkbook.Write("bad-filter", "Sheet",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "Amount")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "nope")),
        ]);
        var error = Assert.Throws<ExcelException>(() =>
            Excel.Scan(path, "Sheet", ["Amount"], ExcelFilter.AtLeast("Amount", 1), _ => { }));
        Assert.Equal(ExcelErrorCode.NonNumericFilter, error.Code);
        Assert.Equal(2u, error.Row);
        Assert.Equal(1u, error.Column);
        Assert.Contains("Sheet!A2", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Header_and_sheet_errors_are_specific()
    {
        var path = TinyWorkbook.Write("headers", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "A"), TinyWorkbook.Text(1, "A")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "x"), TinyWorkbook.Text(1, "y")),
        ]);
        Assert.Equal(ExcelErrorCode.SheetNotFound, Assert.Throws<ExcelException>(() => Excel.Scan(path, "Missing", ["A"], _ => { })).Code);
        Assert.Equal(ExcelErrorCode.HeaderNotFound, Assert.Throws<ExcelException>(() => Excel.Scan(path, "Data", ["B"], _ => { })).Code);
        Assert.Equal(ExcelErrorCode.DuplicateName, Assert.Throws<ExcelException>(() => Excel.Scan(path, "Data", ["A", "A"], _ => { })).Code);
        Assert.Equal(ExcelErrorCode.AmbiguousHeader, Assert.Throws<ExcelException>(() => Excel.Scan(path, "Data", ["A"], _ => { })).Code);
        Assert.Equal(ExcelErrorCode.EmptyName, Assert.Throws<ExcelException>(() => Excel.Scan(path, "Data", [""], _ => { })).Code);
    }

    [Fact]
    public void Empty_sheet_emits_no_batches_and_limits_flush_partial_batches()
    {
        var empty = TinyWorkbook.Write("empty", "Data", [TinyWorkbook.Row(1, TinyWorkbook.Text(0, "A"))]);
        var calls = 0;
        Excel.Scan(empty, "Data", ["A"], _ => calls++);
        Assert.Equal(0, calls);

        var path = TinyWorkbook.Write("batches", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "a")),
            TinyWorkbook.Row(3, TinyWorkbook.Text(0, "b")),
            TinyWorkbook.Row(4, TinyWorkbook.Text(0, "c")),
            TinyWorkbook.Row(5, TinyWorkbook.Text(0, "d")),
            TinyWorkbook.Row(6, TinyWorkbook.Text(0, "e")),
        ]);
        var sizes = new List<int>();
        Excel.Scan(path, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 2, MaxBytes = 1024 * 1024 }, batch => sizes.Add(batch.RowCount));
        Assert.Equal([2, 2, 1], sizes);
    }

    [Fact]
    public void Byte_limit_flushes_and_an_oversized_row_is_rejected()
    {
        var path = TinyWorkbook.Write("bytes", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "abcdefgh")),
            TinyWorkbook.Row(3, TinyWorkbook.Text(0, "ijklmnop")),
        ]);
        var sizes = new List<int>();
        Excel.Scan(path, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 1024, MaxBytes = 44 }, batch => sizes.Add(batch.RowCount));
        Assert.Equal([1, 1], sizes);

        var wide = TinyWorkbook.Write("wide", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "0123456789abcdef")),
        ]);
        var error = Assert.Throws<ExcelException>(() =>
            Excel.Scan(wide, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 10, MaxBytes = 40 }, _ => { }));
        Assert.Equal(ExcelErrorCode.OversizedRow, error.Code);
    }

    [Fact]
    public void Copied_values_survive_the_next_batch()
    {
        var path = TinyWorkbook.Write("copy", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Shared(0, "first")),
            TinyWorkbook.Row(3, TinyWorkbook.Text(0, "second")),
        ]);
        string? kept = null;
        ExcelCellValue copied = default;
        var batchIndex = 0;
        Excel.Scan(path, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 1 }, batch =>
        {
            if (batchIndex == 0)
            {
                kept = batch[0].GetString(0);
                copied = batch[0].Copy(0);
            }
            else
            {
                Assert.Equal("first", kept);
                Assert.Equal("first", copied.GetString());
                Assert.Equal("second", batch[0].GetString(0));
            }

            batchIndex++;
        });
        Assert.Equal(2, batchIndex);
        Assert.Equal("first", kept);
        Assert.Equal("first", copied.GetString());
    }

    [Fact]
    public void Stop_returns_normally_and_a_callback_exception_is_preserved()
    {
        var path = TinyWorkbook.Write("stop", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Number(0, 1)),
            TinyWorkbook.Row(3, TinyWorkbook.Number(0, 2)),
            TinyWorkbook.Row(4, TinyWorkbook.Number(0, 3)),
        ]);
        var seen = 0;
        Excel.Scan(path, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 1 }, batch =>
        {
            seen += batch.RowCount;
            if (seen == 2)
                batch.Stop();
        });
        Assert.Equal(2, seen);

        var error = Assert.Throws<InvalidOperationException>(() =>
            Excel.Scan(path, "Data", ["V"], _ => throw new InvalidOperationException("boom")));
        Assert.Equal("boom", error.Message);
        seen = 0;
        Excel.Scan(path, "Data", ["V"], _ => seen++);
        Assert.Equal(1, seen);
    }

    [Fact]
    public void Cancellation_is_repeatable_and_scans_stay_isolated()
    {
        var path = TinyWorkbook.Write("cancel", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "a")),
            TinyWorkbook.Row(3, TinyWorkbook.Text(0, "b")),
        ]);
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.Throws<OperationCanceledException>(() => Excel.Scan(path, "Data", ["V"], _ => { }, cancelled.Token));
        Assert.Throws<OperationCanceledException>(() => Excel.Scan(path, "Data", ["V"], _ => { }, cancelled.Token));

        using var during = new CancellationTokenSource();
        var delivered = 0;
        Assert.Throws<OperationCanceledException>(() =>
            Excel.Scan(path, "Data", ["V"], null, new ExcelScanSettings { MaxRows = 1 }, _ =>
            {
                delivered++;
                during.Cancel();
            }, during.Token));
        Assert.Equal(1, delivered);

        var left = TinyWorkbook.Write("left", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "L")),
        ]);
        var right = TinyWorkbook.Write("right", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "R")),
        ]);
        string? leftValue = null;
        string? rightValue = null;
        Parallel.Invoke(
            () => Excel.Scan(left, "Data", ["V"], batch => leftValue = batch[0].GetString(0)),
            () => Excel.Scan(right, "Data", ["V"], batch => rightValue = batch[0].GetString(0)));
        Assert.Equal("L", leftValue);
        Assert.Equal("R", rightValue);
    }

    [Fact]
    public void Dates_errors_and_formulas_are_unsupported()
    {
        foreach (var date1904 in new[] { false, true })
        {
            var dated = TinyWorkbook.Write(date1904 ? "date1904" : "date1900", "Data",
            [
                TinyWorkbook.Row(1, TinyWorkbook.Text(0, "When")),
                TinyWorkbook.Row(2, TinyWorkbook.Date(0, 44927)),
            ], date1904);
            var date = Assert.Throws<ExcelException>(() => Excel.Scan(dated, "Data", ["When"], _ => { }));
            Assert.Equal(ExcelErrorCode.UnsupportedValue, date.Code);
            Assert.Contains("unsupported date value at Data!A2", date.Message, StringComparison.Ordinal);
            Assert.Equal(2u, date.Row);
        }

        var formula = TinyWorkbook.Write("formula", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Formula(0, "1+1", "2")),
        ]);
        var cached = Assert.Throws<ExcelException>(() => Excel.Scan(formula, "Data", ["V"], _ => { }));
        Assert.Contains("unsupported formula value at Data!A2", cached.Message, StringComparison.Ordinal);

        var bare = TinyWorkbook.Write("bare", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Formula(0, "1+1", null)),
        ]);
        Assert.Contains("formula", Assert.Throws<ExcelException>(() => Excel.Scan(bare, "Data", ["V"], _ => { })).Message, StringComparison.Ordinal);

        var ignored = TinyWorkbook.Write("ignored", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "Keep"), TinyWorkbook.Text(1, "Other")),
            TinyWorkbook.Row(2, TinyWorkbook.Text(0, "ok"), TinyWorkbook.Formula(1, "1+1", "2")),
        ]);
        var kept = "";
        Excel.Scan(ignored, "Data", ["Keep"], batch => kept = batch[0].GetString(0));
        Assert.Equal("ok", kept);

        var broken = TinyWorkbook.Write("error", "Data",
        [
            TinyWorkbook.Row(1, TinyWorkbook.Text(0, "V")),
            TinyWorkbook.Row(2, TinyWorkbook.Error(0, "#DIV/0!")),
        ]);
        var cellError = Assert.Throws<ExcelException>(() => Excel.Scan(broken, "Data", ["V"], _ => { }));
        Assert.Contains("unsupported error value at Data!A2", cellError.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Malformed_bytes_are_rejected()
    {
        var path = Path.Combine(Path.GetTempPath(), "ferrum-bad-" + Guid.NewGuid().ToString("N") + ".xlsx");
        File.WriteAllText(path, "this is not a workbook");
        var error = Assert.Throws<ExcelException>(() => Excel.Scan(path, "Data", ["A"], _ => { }));
        Assert.Equal(ExcelErrorCode.MalformedWorkbook, error.Code);
    }

    [Fact]
    public void Missing_file_is_an_io_error()
    {
        var error = Assert.Throws<ExcelException>(() =>
            Excel.Scan(Path.Combine(Path.GetTempPath(), "ferrum-missing-" + Guid.NewGuid().ToString("N") + ".xlsx"), "Data", ["A"], _ => { }));
        Assert.Equal(ExcelErrorCode.Io, error.Code);
    }
}

[Collection(PolicyCollection.Name)]
public class NativeContractTests(PolicyFileFixture fixture)
{
    [Fact]
    public void Sample_contract_matches_the_filtered_fixture()
    {
        long count = 0;
        long totalCents = 0;
        var regions = new Dictionary<string, int>();
        string? first = null;
        string? last = null;

        Excel.Scan(
            path: fixture.Path,
            sheet: "Policies",
            columns: ["PolicyId", "Region", "PremiumCents"],
            filter: ExcelFilter.AtLeast("PremiumCents", 100_000),
            onBatch: batch =>
            {
                foreach (var row in batch)
                {
                    count++;
                    totalCents += row.GetInt64(2);
                    var region = row.GetString(1);
                    regions[region] = regions.GetValueOrDefault(region) + 1;
                    first ??= row.GetString(0);
                    last = row.GetString(0);
                    Assert.Equal(row.SourceRow, int.Parse(row.GetString(0)[1..], System.Globalization.CultureInfo.InvariantCulture) + 1);
                }
            });

        Assert.Equal(10_000, count);
        Assert.Equal(1_049_500_000, totalCents);
        Assert.Equal("P000900", first);
        Assert.Equal("P099999", last);
        Assert.Equal(2_500, regions["IE"]);
        Assert.Equal(2_500, regions["GB"]);
        Assert.Equal(2_500, regions["FR"]);
        Assert.Equal(2_500, regions["DE"]);

        long all = 0;
        long sum = 0;
        Excel.Scan(fixture.Path, "Policies", ["PolicyId", "PremiumCents"], batch =>
        {
            foreach (var row in batch)
            {
                all++;
                sum += row.GetInt64(1);
            }
        });
        Assert.Equal(PolicyExpectations.UnfilteredRows, all);
        Assert.Equal(PolicyExpectations.UnfilteredSumCents, sum);
    }
}
