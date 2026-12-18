using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Text;

namespace RetailStore.Domain.Lists;

/// <summary>The export of a list (docs/93): CSV for any program (UTF-8 with BOM, so Excel reads Arabic) and a real Excel file
/// (.xlsx, Office Open XML written here, no library). A text that starts with = + - @ is written with a quote first, so a
/// spreadsheet never runs it as a formula (CSV injection).</summary>
public static class TableExport
{
    public static string SafeText(string? s)
    {
        string v = s ?? "";
        return v.Length > 0 && "=+-@\t\r".Contains(v[0]) ? "'" + v : v;
    }

    private static string CsvField(string s)
    {
        string v = SafeText(s);
        return v.IndexOfAny([',', '"', '\n', '\r']) >= 0 ? "\"" + v.Replace("\"", "\"\"") + "\"" : v;
    }

    /// <summary>CSV: the header then each row; cells are the texts shown, numbers as numbers (invariant, no grouping).</summary>
    public static byte[] Csv(IReadOnlyList<string> headers, IEnumerable<IReadOnlyList<object?>> rows)
    {
        var sb = new StringBuilder();
        sb.Append(string.Join(",", headers.Select(CsvField))).Append("\r\n");
        foreach (var r in rows)
        {
            sb.Append(string.Join(",", r.Select(v => v switch
            {
                null => "",
                decimal d => d.ToString(CultureInfo.InvariantCulture),
                int i => i.ToString(CultureInfo.InvariantCulture),
                DateTime t => t.ToString(t.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
                bool b => b ? "1" : "0",
                _ => CsvField(v.ToString() ?? ""),
            }))).Append("\r\n");
        }
        return [.. Encoding.UTF8.GetPreamble(), .. Encoding.UTF8.GetBytes(sb.ToString())];
    }

    /// <summary>An .xlsx of one sheet: the header in bold, numbers as numbers, dates as dates, texts inline; the sheet right to
    /// left when the interface is.</summary>
    public static byte[] Xlsx(IReadOnlyList<string> headers, IEnumerable<IReadOnlyList<object?>> rows, bool rightToLeft)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
        {
            void Add(string name, string xml)
            {
                var e = zip.CreateEntry(name, CompressionLevel.Optimal);
                using var w = new StreamWriter(e.Open(), new UTF8Encoding(false));
                w.Write(xml);
            }
            Add("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                "</Types>");
            Add("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");
            Add("xl/workbook.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Add("xl/_rels/workbook.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "</Relationships>");
            // styles: 0 normal, 1 bold header, 2 date, 3 date and time, 4 money #,##0.00
            Add("xl/styles.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<numFmts count=\"2\"><numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/><numFmt numFmtId=\"165\" formatCode=\"yyyy-mm-dd hh:mm\"/></numFmts>" +
                "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"5\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
                "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                "<xf numFmtId=\"165\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>" +
                "</styleSheet>");
            var sheet = new StringBuilder();
            sheet.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>")
                 .Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
                 .Append("<sheetViews><sheetView workbookViewId=\"0\"").Append(rightToLeft ? " rightToLeft=\"1\"" : "")
                 .Append("/></sheetViews><sheetData>");
            int rowNo = 1;
            sheet.Append(Row(rowNo++, headers.Select(h => (object?)h).ToList(), header: true));
            foreach (var r in rows)
            {
                sheet.Append(Row(rowNo++, r, header: false));
            }
            sheet.Append("</sheetData></worksheet>");
            Add("xl/worksheets/sheet1.xml", sheet.ToString());
        }
        return ms.ToArray();
    }

    public static string ColumnName(int index)
    {
        string s = "";
        for (int n = index + 1; n > 0; n = (n - 1) / 26)
        {
            s = (char)('A' + (n - 1) % 26) + s;
        }
        return s;
    }

    private static string Row(int rowNo, IReadOnlyList<object?> cells, bool header)
    {
        var sb = new StringBuilder("<row r=\"" + rowNo + "\">");
        for (int i = 0; i < cells.Count; i++)
        {
            string at = ColumnName(i) + rowNo;
            switch (cells[i])
            {
                case null:
                    break;
                case decimal d:
                    sb.Append("<c r=\"").Append(at).Append("\" s=\"4\"><v>").Append(d.ToString(CultureInfo.InvariantCulture)).Append("</v></c>");
                    break;
                case int n:
                    sb.Append("<c r=\"").Append(at).Append("\"><v>").Append(n.ToString(CultureInfo.InvariantCulture)).Append("</v></c>");
                    break;
                case DateTime t:
                    double serial = (t - new DateTime(1899, 12, 30)).TotalDays;
                    sb.Append("<c r=\"").Append(at).Append("\" s=\"").Append(t.TimeOfDay == TimeSpan.Zero ? 2 : 3).Append("\"><v>")
                      .Append(serial.ToString(CultureInfo.InvariantCulture)).Append("</v></c>");
                    break;
                case bool b:
                    sb.Append("<c r=\"").Append(at).Append("\" t=\"b\"><v>").Append(b ? 1 : 0).Append("</v></c>");
                    break;
                default:
                    sb.Append("<c r=\"").Append(at).Append("\" t=\"inlineStr\"").Append(header ? " s=\"1\"" : "").Append("><is><t xml:space=\"preserve\">")
                      .Append(SecurityElement.Escape(SafeText(cells[i]!.ToString()))).Append("</t></is></c>");
                    break;
            }
        }
        return sb.Append("</row>").ToString();
    }
}
