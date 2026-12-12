namespace Ferrum.Excel;

/// <summary>
/// Batch limits. The scanner flushes when the next accepted row would exceed either limit.
/// </summary>
public readonly record struct ExcelScanSettings
{
    public ExcelScanSettings()
    {
        MaxRows = 1024;
        MaxBytes = 1024 * 1024;
    }

    public int MaxRows { get; init; }

    public int MaxBytes { get; init; }

    public static ExcelScanSettings Default => new();
}
