using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace Ferrum.Excel.Tests;

internal static class TinyWorkbook
{
    private static readonly UTF8Encoding Utf8 = new(encoderShouldEmitUTF8Identifier: false);

    public static string Write(string name, string sheet, IReadOnlyList<Row> rows, bool date1904 = false)
    {
        var path = Path.Combine(Path.GetTempPath(), $"ferrum-{name}-{Guid.NewGuid():N}.xlsx");
        var shared = new List<string>();
        foreach (var row in rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Kind == SheetCell.Shared && !shared.Contains(cell.Text!, StringComparer.Ordinal))
                    shared.Add(cell.Text!);
            }
        }

        using var stream = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create);
        Add(zip, "[Content_Types].xml", ContentTypes());
        Add(zip, "_rels/.rels", RootRels());
        Add(zip, "xl/workbook.xml", WorkbookXml(sheet, date1904));
        Add(zip, "xl/_rels/workbook.xml.rels", WorkbookRels());
        Add(zip, "xl/styles.xml", StylesXml());
        Add(zip, "xl/sharedStrings.xml", SharedXml(shared));
        Add(zip, "xl/worksheets/sheet1.xml", SheetXml(rows, shared));
        return path;
    }

    public static Row Row(uint number, params Cell[] cells) => new(number, cells);

    public static Cell Text(uint column, string value) => new(column, SheetCell.Inline, value, 0, false, null, null);

    public static Cell Shared(uint column, string value) => new(column, SheetCell.Shared, value, 0, false, null, null);

    public static Cell Number(uint column, double value) => new(column, SheetCell.Number, null, value, false, null, null);

    public static Cell Bool(uint column, bool value) => new(column, SheetCell.Bool, null, 0, value, null, null);

    public static Cell Formula(uint column, string formula, string? cached) =>
        new(column, SheetCell.Formula, null, 0, false, formula, cached);

    public static Cell Date(uint column, double serial) => new(column, SheetCell.Date, null, serial, false, null, null);

    public static Cell Error(uint column, string value) => new(column, SheetCell.Error, value, 0, false, null, null);

    private static void Add(ZipArchive zip, string name, string body)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.NoCompression);
        using var writer = new StreamWriter(entry.Open(), Utf8);
        writer.Write(body);
    }

    private static string SheetXml(IReadOnlyList<Row> rows, List<string> shared)
    {
        var body = new StringBuilder();
        body.Append("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>""");
        foreach (var row in rows)
        {
            body.Append(CultureInfo.InvariantCulture, $"<row r=\"{row.Number}\">");
            foreach (var cell in row.Cells)
            {
                var reference = ColumnLetter(cell.Column) + row.Number.ToString(CultureInfo.InvariantCulture);
                switch (cell.Kind)
                {
                    case SheetCell.Inline:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{Escape(cell.Text)}</t></is></c>");
                        break;
                    case SheetCell.Shared:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\" t=\"s\"><v>{shared.IndexOf(cell.Text!)}</v></c>");
                        break;
                    case SheetCell.Number:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\"><v>{cell.Number.ToString("R", CultureInfo.InvariantCulture)}</v></c>");
                        break;
                    case SheetCell.Bool:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\" t=\"b\"><v>{(cell.Bool ? 1 : 0)}</v></c>");
                        break;
                    case SheetCell.Formula:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\"><f>{Escape(cell.Formula)}</f>");
                        if (cell.Cached is not null)
                            body.Append(CultureInfo.InvariantCulture, $"<v>{Escape(cell.Cached)}</v>");
                        body.Append("</c>");
                        break;
                    case SheetCell.Date:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\" s=\"1\"><v>{cell.Number.ToString("R", CultureInfo.InvariantCulture)}</v></c>");
                        break;
                    case SheetCell.Error:
                        body.Append(CultureInfo.InvariantCulture, $"<c r=\"{reference}\" t=\"e\"><v>{Escape(cell.Text)}</v></c>");
                        break;
                }
            }

            body.Append("</row>");
        }

        body.Append("</sheetData></worksheet>");
        return body.ToString();
    }

    private static string SharedXml(IReadOnlyList<string> shared)
    {
        var body = new StringBuilder();
        body.Append(CultureInfo.InvariantCulture, $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{shared.Count}" uniqueCount="{shared.Count}">""");
        foreach (var value in shared)
            body.Append(CultureInfo.InvariantCulture, $"<si><t xml:space=\"preserve\">{Escape(value)}</t></si>");
        body.Append("</sst>");
        return body.ToString();
    }

    private static string ColumnLetter(uint column)
    {
        var value = column + 1;
        Span<char> buffer = stackalloc char[4];
        var index = buffer.Length;
        while (value > 0)
        {
            value--;
            buffer[--index] = (char)('A' + (value % 26));
            value /= 26;
        }

        return new string(buffer[index..]);
    }

    private static string Escape(string? value) =>
        (value ?? "").Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace(">", "&gt;", StringComparison.Ordinal);

    private static string ContentTypes() =>
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>""";

    private static string RootRels() =>
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""";

    private static string WorkbookXml(string sheet, bool date1904) =>
        $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="{(date1904 ? "1" : "0")}"/><sheets><sheet name="{Escape(sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>""";

    private static string WorkbookRels() =>
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>""";

    private static string StylesXml() =>
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>""";
}

internal enum SheetCell
{
    Inline,
    Shared,
    Number,
    Bool,
    Formula,
    Date,
    Error,
}

internal readonly record struct Row(uint Number, Cell[] Cells);

internal readonly record struct Cell(uint Column, SheetCell Kind, string? Text, double Number, bool Bool, string? Formula, string? Cached);
