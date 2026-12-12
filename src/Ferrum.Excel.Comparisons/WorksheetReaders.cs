namespace Ferrum.Excel.Comparisons;

public static class WorksheetReaders
{
    public static IReadOnlyList<IWorksheetReader> All { get; } =
    [
        new SylvanWorksheetReader(),
        new ExcelDataReaderWorksheetReader(),
        new ExcelReaderNetWorksheetReader(),
        new ClosedXmlWorksheetReader(),
        new HypaxelWorksheetReader(),
        new XLSightWorksheetReader(),
    ];
}
