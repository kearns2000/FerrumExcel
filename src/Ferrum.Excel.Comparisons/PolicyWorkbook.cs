using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace Ferrum.Excel.Comparisons;

/// <summary>
/// Streams an xlsx package. The policies fixture uses the shared-string table, which is what
/// Excel writes for text, so open cost includes that table as well as the worksheet XML.
/// </summary>
public static class PolicyWorkbook
{
    private static readonly UTF8Encoding Utf8 = new(encoderShouldEmitUTF8Identifier: false);

    public static void Write(string path, WorkbookShape shape)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        if (shape.RowCount <= 0)
            throw new ArgumentOutOfRangeException(nameof(shape), "Row count must be positive.");
        if (shape.ColumnCount is < 1 or > 16384)
            throw new ArgumentOutOfRangeException(nameof(shape), "Column count is out of range.");

        var directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory))
            Directory.CreateDirectory(directory);

        var columnNames = new string[shape.ColumnCount];
        var kinds = new ColumnKind[shape.ColumnCount];
        for (var column = 1; column <= shape.ColumnCount; column++)
        {
            columnNames[column - 1] = ColumnLetter(column);
            kinds[column - 1] = shape.Kind(column);
        }

        var headerCount = shape.ColumnCount;
        var policyBase = headerCount;
        var regionBase = headerCount + shape.RowCount;
        var groupBase = regionBase + 4;
        var uniqueColumns = new List<int>();
        var groupColumns = new List<int>();
        for (var index = 0; index < kinds.Length; index++)
        {
            if (kinds[index] == ColumnKind.UniqueText)
                uniqueColumns.Add(index);
            else if (kinds[index] == ColumnKind.GroupText)
                groupColumns.Add(index);
        }

        var uniqueBase = shape.UniqueUnusedStrings ? regionBase + 4 : groupBase + 50;
        var uniqueCount = uniqueBase + (shape.RowCount * uniqueColumns.Count);
        if (!shape.UniqueUnusedStrings)
            uniqueCount = groupBase + 50;

        var stringRefs = headerCount + (shape.RowCount * (2 + groupColumns.Count + uniqueColumns.Count));

        using var stream = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 20);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create);
        WriteText(zip, "[Content_Types].xml", ContentTypes());
        WriteText(zip, "_rels/.rels", RootRels());
        WriteText(zip, "xl/workbook.xml", WorkbookXml(shape.SheetName, date1904: false));
        WriteText(zip, "xl/_rels/workbook.xml.rels", WorkbookRels(includeSharedStrings: true));
        WriteText(zip, "xl/styles.xml", StylesXml(includeDateFormat: false));
        WriteSharedStrings(zip, shape, uniqueColumns, stringRefs, uniqueCount);
        WriteSheet(zip, shape, columnNames, kinds, policyBase, regionBase, groupBase, uniqueBase);
    }

    public static string ColumnLetter(int column)
    {
        Span<char> buffer = stackalloc char[4];
        var index = buffer.Length;
        var value = column;
        while (value > 0)
        {
            value--;
            buffer[--index] = (char)('A' + (value % 26));
            value /= 26;
        }

        return new string(buffer[index..]);
    }

    private static void WriteSharedStrings(
        ZipArchive zip,
        WorkbookShape shape,
        List<int> uniqueColumns,
        int stringRefs,
        int uniqueCount)
    {
        using var writer = Open(zip, "xl/sharedStrings.xml");
        writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"");
        writer.Write(stringRefs);
        writer.Write("\" uniqueCount=\"");
        writer.Write(uniqueCount);
        writer.Write("\">");

        for (var column = 1; column <= shape.ColumnCount; column++)
            WriteSi(writer, PolicyExpectations.Header(column, shape));

        for (var n = 1; n <= shape.RowCount; n++)
            WriteSi(writer, PolicyExpectations.PolicyId(n));

        foreach (var region in PolicyExpectations.Regions)
            WriteSi(writer, region);

        if (!shape.UniqueUnusedStrings)
        {
            for (var group = 0; group < 50; group++)
                WriteSi(writer, string.Create(CultureInfo.InvariantCulture, $"Group-{group}"));
        }
        else
        {
            for (var n = 1; n <= shape.RowCount; n++)
            {
                foreach (var index in uniqueColumns)
                    WriteSi(writer, PolicyExpectations.UniqueText(n, index + 1));
            }
        }

        writer.Write("</sst>");
    }

    private static void WriteSheet(
        ZipArchive zip,
        WorkbookShape shape,
        string[] columnNames,
        ColumnKind[] kinds,
        int policyBase,
        int regionBase,
        int groupBase,
        int uniqueBase)
    {
        using var writer = Open(zip, "xl/worksheets/sheet1.xml");
        var lastColumn = columnNames[^1];
        var lastRow = shape.RowCount + 1;
        writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        writer.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A1:");
        writer.Write(lastColumn);
        writer.Write(lastRow);
        writer.Write("\"/><sheetData>");

        writer.Write("<row r=\"1\">");
        for (var index = 0; index < shape.ColumnCount; index++)
            WriteShared(writer, columnNames[index], 1, index);
        writer.Write("</row>");

        var uniqueOrdinal = new int[shape.ColumnCount];
        var seenUnique = 0;
        for (var index = 0; index < kinds.Length; index++)
        {
            if (kinds[index] == ColumnKind.UniqueText)
                uniqueOrdinal[index] = seenUnique++;
        }

        var uniqueWidth = seenUnique;
        for (var n = 1; n <= shape.RowCount; n++)
        {
            var row = n + 1;
            writer.Write("<row r=\"");
            writer.Write(row);
            writer.Write("\">");
            for (var index = 0; index < kinds.Length; index++)
            {
                var column = index + 1;
                switch (kinds[index])
                {
                    case ColumnKind.PolicyId:
                        WriteShared(writer, columnNames[index], row, policyBase + n - 1);
                        break;
                    case ColumnKind.Region:
                        WriteShared(writer, columnNames[index], row, regionBase + (n % 4));
                        break;
                    case ColumnKind.Premium:
                        WriteNumber(writer, columnNames[index], row, PolicyExpectations.PremiumCents(n));
                        break;
                    case ColumnKind.EvenNumber:
                        WriteNumber(writer, columnNames[index], row, PolicyExpectations.EvenNumber(n, column));
                        break;
                    case ColumnKind.GroupText:
                        WriteShared(writer, columnNames[index], row, groupBase + ((n + column) % 50));
                        break;
                    case ColumnKind.UniqueText:
                        var ordinal = ((n - 1) * uniqueWidth) + uniqueOrdinal[index];
                        WriteShared(writer, columnNames[index], row, uniqueBase + ordinal);
                        break;
                }
            }

            writer.Write("</row>");
        }

        writer.Write("</sheetData></worksheet>");
    }

    private static void WriteShared(StreamWriter writer, string column, int row, int index)
    {
        writer.Write("<c r=\"");
        writer.Write(column);
        writer.Write(row);
        writer.Write("\" t=\"s\"><v>");
        writer.Write(index);
        writer.Write("</v></c>");
    }

    private static void WriteNumber(StreamWriter writer, string column, int row, long value)
    {
        writer.Write("<c r=\"");
        writer.Write(column);
        writer.Write(row);
        writer.Write("\"><v>");
        writer.Write(value);
        writer.Write("</v></c>");
    }

    private static void WriteSi(StreamWriter writer, string text)
    {
        writer.Write("<si><t xml:space=\"preserve\">");
        WriteEscaped(writer, text);
        writer.Write("</t></si>");
    }

    internal static void WriteEscaped(StreamWriter writer, string text)
    {
        foreach (var ch in text)
        {
            switch (ch)
            {
                case '&': writer.Write("&amp;"); break;
                case '<': writer.Write("&lt;"); break;
                case '>': writer.Write("&gt;"); break;
                default: writer.Write(ch); break;
            }
        }
    }

    private static StreamWriter Open(ZipArchive zip, string name)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        return new StreamWriter(entry.Open(), Utf8, 1 << 20, leaveOpen: false);
    }

    private static void WriteText(ZipArchive zip, string name, string text)
    {
        using var writer = Open(zip, name);
        writer.Write(text);
    }

    private static string ContentTypes() =>
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
          <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
          <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
        </Types>
        """;

    private static string RootRels() =>
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>
        """;

    internal static string WorkbookXml(string sheetName, bool date1904)
    {
        var builder = new StringBuilder();
        builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        builder.Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><workbookPr date1904=\"");
        builder.Append(date1904 ? "1" : "0");
        builder.Append("\"/><sheets><sheet name=\"");
        builder.Append(sheetName.Replace("&", "&amp;").Replace("\"", "&quot;"));
        builder.Append("\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
        return builder.ToString();
    }

    internal static string WorkbookRels(bool includeSharedStrings)
    {
        var shared = includeSharedStrings
            ? "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>"
            : "";
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" + shared + "</Relationships>";
    }

    internal static string StylesXml(bool includeDateFormat)
    {
        var count = includeDateFormat ? 2 : 1;
        var date = includeDateFormat
            ? "<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
            : "";
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"" + count + "\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" + date + "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>";
    }
}
