using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace RetailStore.Domain.Common;

/// <summary>The first sheet of an Excel workbook (.xlsx) as rows of texts, and a one-sheet workbook written from rows: what
/// DoCmd.TransferSpreadsheet / DoCmd.OutputTo do for the opening stock of Access (docs/53), without a spreadsheet library. The cells
/// are read by their column letters (an empty cell keeps its place), the shared strings, inline strings, numbers (invariant) and
/// booleans; formulas are read by their cached value.</summary>
public static class XlsxSheet
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The rows of the first sheet; throws InvalidDataException when the file is not a workbook.</summary>
    public static List<List<string>> Read(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read);
        var shared = new List<string>();
        var sst = zip.GetEntry("xl/sharedStrings.xml");
        if (sst is not null)
        {
            foreach (var si in Load(sst).Root!.Elements(Main + "si"))
            {
                shared.Add(string.Concat(si.Descendants(Main + "t").Select(t => t.Value)));
            }
        }
        var sheet = zip.GetEntry(FirstSheetPath(zip)) ?? throw new InvalidDataException("The workbook has no sheet.");
        var rows = new List<List<string>>();
        foreach (var row in Load(sheet).Root!.Element(Main + "sheetData")?.Elements(Main + "row") ?? [])
        {
            var cells = new List<string>();
            foreach (var c in row.Elements(Main + "c"))
            {
                int col = ColumnIndex((string?)c.Attribute("r"), cells.Count);
                while (cells.Count < col)
                {
                    cells.Add("");
                }
                string type = (string?)c.Attribute("t") ?? "n";
                string value = type switch
                {
                    "s" => int.TryParse(c.Element(Main + "v")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i) && i >= 0
                           && i < shared.Count ? shared[i] : "",
                    "inlineStr" => string.Concat(c.Element(Main + "is")?.Descendants(Main + "t").Select(t => t.Value) ?? []),
                    "b" => c.Element(Main + "v")?.Value == "1" ? "TRUE" : "FALSE",
                    _ => c.Element(Main + "v")?.Value ?? "",
                };
                cells.Add(value);
            }
            rows.Add(cells);
        }
        return rows;
    }

    /// <summary>A workbook of one sheet (right to left when asked): text cells as inline strings, the numbers of the numeric columns
    /// as numbers.</summary>
    public static byte[] Write(IReadOnlyList<string> titles, IEnumerable<IReadOnlyList<object?>> rows, bool rightToLeft)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
        {
            Add(zip, "[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "</Types>");
            Add(zip, "_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");
            Add(zip, "xl/workbook.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Add(zip, "xl/_rels/workbook.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "</Relationships>");
            var data = new XElement(Main + "sheetData");
            int r = 1;
            data.Add(Row(r++, titles.Cast<object?>().ToList()));
            foreach (var row in rows)
            {
                data.Add(Row(r++, row));
            }
            var ws = new XElement(Main + "worksheet",
                new XElement(Main + "sheetViews", new XElement(Main + "sheetView", new XAttribute("workbookViewId", 0),
                                                               rightToLeft ? new XAttribute("rightToLeft", 1) : null)),
                data);
            Add(zip, "xl/worksheets/sheet1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                                                 ws.ToString(SaveOptions.DisableFormatting));
        }
        return ms.ToArray();
    }

    /// <summary>The column of a cell reference ("C7" = 2); the next column when there is none.</summary>
    public static int ColumnIndex(string? reference, int next)
    {
        if (string.IsNullOrEmpty(reference))
        {
            return next;
        }
        int n = 0;
        foreach (char ch in reference)
        {
            if (ch is >= 'A' and <= 'Z')
            {
                n = n * 26 + (ch - 'A' + 1);
            }
            else if (ch is >= 'a' and <= 'z')
            {
                n = n * 26 + (ch - 'a' + 1);
            }
            else
            {
                break;
            }
        }
        return n == 0 ? next : n - 1;
    }

    /// <summary>The letters of a column (0 = "A").</summary>
    public static string ColumnName(int index)
    {
        var sb = new StringBuilder();
        for (int n = index + 1; n > 0; n = (n - 1) / 26)
        {
            sb.Insert(0, (char)('A' + (n - 1) % 26));
        }
        return sb.ToString();
    }

    private static XElement Row(int r, IReadOnlyList<object?> values)
    {
        var row = new XElement(Main + "row", new XAttribute("r", r));
        for (int i = 0; i < values.Count; i++)
        {
            string at = ColumnName(i) + r.ToString(CultureInfo.InvariantCulture);
            switch (values[i])
            {
                case null:
                    break;
                case decimal or double or int or long or float:
                    row.Add(new XElement(Main + "c", new XAttribute("r", at),
                                         new XElement(Main + "v", Convert.ToString(values[i], CultureInfo.InvariantCulture))));
                    break;
                default:
                    row.Add(new XElement(Main + "c", new XAttribute("r", at), new XAttribute("t", "inlineStr"),
                                         new XElement(Main + "is", new XElement(Main + "t", Convert.ToString(values[i], CultureInfo.InvariantCulture)))));
                    break;
            }
        }
        return row;
    }

    private static string FirstSheetPath(ZipArchive zip)
    {
        var wb = zip.GetEntry("xl/workbook.xml");
        var rels = zip.GetEntry("xl/_rels/workbook.xml.rels");
        if (wb is not null && rels is not null)
        {
            string? id = (string?)Load(wb).Root?.Element(Main + "sheets")?.Elements(Main + "sheet").FirstOrDefault()?.Attribute(Rel + "id");
            string? target = Load(rels).Root?.Elements(PackageRel + "Relationship")
                .FirstOrDefault(x => (string?)x.Attribute("Id") == id)?.Attribute("Target")?.Value;
            if (!string.IsNullOrEmpty(target))
            {
                return target.StartsWith('/') ? target.TrimStart('/') : "xl/" + target;
            }
        }
        return zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal))
                   .Select(e => e.FullName).OrderBy(n => n, StringComparer.Ordinal).FirstOrDefault() ?? "xl/worksheets/sheet1.xml";
    }

    private static XDocument Load(ZipArchiveEntry entry)
    {
        using var s = entry.Open();
        using var reader = XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        return XDocument.Load(reader);
    }

    private static void Add(ZipArchive zip, string name, string xml)
    {
        var e = zip.CreateEntry(name, CompressionLevel.Optimal);
        using var w = new StreamWriter(e.Open(), new UTF8Encoding(false));
        w.Write(xml);
    }
}
