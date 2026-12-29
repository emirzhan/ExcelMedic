using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace ExcelMedic;

public static partial class Files
{
    const string Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string PackageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";

    static bool On(string v) => v == "1" || v == "true";
    static bool Damaged(Exception ex) => ex is InvalidDataException || ex is XmlException ||
        ex is FormatException || ex is IOException || ex is OverflowException;

    static void OpenOfficeXml(Book book, CancellationToken token, bool recover)
    {
        using var source = File.OpenRead(book.Source);
        book.SourceStamp = Stamp(source, token);
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(source, ZipArchiveMode.Read, true);
            _ = zip.Entries.Count;
        }
        catch (InvalidDataException) when (recover)
        {
            zip = new ZipArchive(Reindex(source, token), ZipArchiveMode.Read);
            book.Recovered = true;
            book.Notes.Add(Loc.T("io.reindex"));
        }
        using (zip)
        {
            ValidateZip(zip, token);
            var budget = new Budget();
            var strings = new List<string>();
            var dates = new HashSet<string>();
            void Read(string name, Action read)
            {
                token.ThrowIfCancellationRequested();
                try { read(); }
                catch (Exception ex) when (recover && Damaged(ex))
                {
                    book.Recovered = true;
                    book.Notes.Add(Loc.T("io.corrupt", name));
                }
            }
            Read("[Content_Types].xml", () =>
            {
                var types = SmallPart(zip, "[Content_Types].xml", token);
                if (types.Name.LocalName != "Types") throw new InvalidDataException("Missing Types.");
                if (types.Descendants().Any(e => ((string)e.Attribute("ContentType"))?.IndexOf(
                    "macroEnabled", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    book.Rebuild = true;
                    book.Notes.Add(Loc.T("io.macro"));
                }
            });
            Read("xl/workbook.xml", () => LoadSheets(zip, book, token));
            if (recover)
            {
                foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal) &&
                    e.FullName.EndsWith(".xml", StringComparison.Ordinal)))
                {
                    if (book.Sheets.Any(s => s.Part == entry.FullName)) continue;
                    book.Recovered = true;
                    string label = "Recovered" + (book.Sheets.Count + 1);
                    while (book.Sheets.Any(s => s.Name == label)) label += "_";
                    book.Sheets.Add(new Sheet(label) { Part = entry.FullName });
                    book.Notes.Add(Loc.T("io.orphan", entry.FullName, label));
                }
            }
            if (zip.GetEntry("xl/styles.xml") != null)
                Read("xl/styles.xml", () => LoadStyles(SmallPart(zip, "xl/styles.xml", token), book, dates));
            if (zip.GetEntry("xl/sharedStrings.xml") != null)
                Read("xl/sharedStrings.xml", () =>
                {
                    using var reader = Xml(zip.GetEntry("xl/sharedStrings.xml"), token);
                    if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "sst")
                        throw new InvalidDataException("Invalid shared strings.");
                    while (reader.Read())
                    {
                        if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1 || reader.LocalName != "si") continue;
                        string text = RichText(Element(reader));
                        budget.Charge(48L + 2L * text.Length);
                        strings.Add(text);
                    }
                });
            foreach (var sheet in book.Sheets.ToArray())
            {
                var entry = zip.GetEntry(sheet.Part);
                if (entry == null && recover)
                {
                    book.Recovered = true;
                    book.Notes.Add(Loc.T("io.corrupt", sheet.Part));
                    book.Sheets.Remove(sheet);
                    continue;
                }
                if (entry == null) throw new InvalidDataException("Missing sheet: " + sheet.Part);
                Read(sheet.Part, () => LoadSheet(entry, book, sheet, budget, dates, strings, token, recover));
            }

            if (book.Sheets.Count == 0 || (book.Recovered && !book.Sheets.Any(s => s.Rows.Count > 0)))
                throw new InvalidDataException(Loc.T("io.nothing"));
            int links = 0, comments = 0, objects = 0;
            foreach (var entry in zip.Entries)
            {
                string name = entry.FullName;
                if (name.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)) book.Signed = true;
                if (name.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase)) book.Images++;
                if (name.StartsWith("xl/embeddings/", StringComparison.OrdinalIgnoreCase)) objects++;
                if (name.StartsWith("xl/comments", StringComparison.OrdinalIgnoreCase) ||
                    name.StartsWith("xl/threadedComments/", StringComparison.OrdinalIgnoreCase)) comments++;
                if (name == "xl/connections.xml") book.Notes.Add(Loc.T("io.connections"));
                if (name == "docProps/core.xml" || name == "docProps/custom.xml") book.Notes.Add(Loc.T("io.properties", name));
                if (name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                {
                    if (!book.Rebuild) book.Notes.Add(Loc.T("io.macro"));
                    book.Rebuild = true;
                }
                if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                    Read(name, () =>
                    {
                        using var rel = Xml(entry, token);
                        while (rel.Read())
                            if (rel.NodeType == XmlNodeType.Element && rel.GetAttribute("TargetMode") == "External") links++;
                    });
            }
            if (links > 0) book.Notes.Add(Loc.T("io.links", links));
            if (comments > 0) book.Notes.Add(Loc.T("io.comments", comments));
            if (objects > 0) book.Notes.Add(Loc.T("io.objects", objects));
            if (book.Signed) book.Notes.Add(Loc.T("io.signed"));
            if (book.Protected) book.Notes.Add(Loc.T("io.protected"));
            if (book.Recovered)
            {
                book.Rebuild = true;
                foreach (var sheet in book.Sheets)
                    book.Notes.Add(Loc.T("io.recovered", sheet.Name, sheet.Rows.Count,
                        sheet.Rows.Sum(r => r.Values.LongCount(v => !string.IsNullOrEmpty(v)))));
            }
        }
    }

    static void LoadSheets(ZipArchive zip, Book book, CancellationToken token)
    {
        var wb = SmallPart(zip, "xl/workbook.xml", token);
        XNamespace ns = wb.Name.Namespace;
        if (wb.Name.LocalName != "workbook") throw new InvalidDataException("Missing workbook.");
        book.Date1904 = On((string)wb.Element(ns + "workbookPr")?.Attribute("date1904"));
        book.Protected = wb.Element(ns + "workbookProtection") != null;
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var link in SmallPart(zip, "xl/_rels/workbook.xml.rels", token).Elements())
        {
            string id = (string)link.Attribute("Id");
            string target = (string)link.Attribute("Target");
            if (id == null || target == null || (string)link.Attribute("TargetMode") == "External" ||
                !((string)link.Attribute("Type") ?? "").EndsWith("/worksheet", StringComparison.Ordinal)) continue;
            string part = target.StartsWith("/", StringComparison.Ordinal) ? target.Substring(1) : "xl/" + target;
            CheckName(part);
            if (targets.ContainsKey(id)) throw new InvalidDataException("Duplicate relationship.");
            targets[id] = part;
        }
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var parts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in wb.Descendants(ns + "sheet"))
        {
            string name = (string)item.Attribute("name");
            string key = item.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
            if (key == null || string.IsNullOrEmpty(name) || !names.Add(name)) throw new InvalidDataException("Sheet definition.");
            if (!targets.TryGetValue(key, out string part))
            {
                if (!SmallPart(zip, "xl/_rels/workbook.xml.rels", token).Elements().Any(e =>
                    (string)e.Attribute("Id") == key && ((string)e.Attribute("Type") ?? "").EndsWith("/chartsheet", StringComparison.Ordinal)))
                    throw new InvalidDataException("Missing worksheet relationship.");
                book.Notes.Add(Loc.T("io.chart", name));
                continue;
            }
            if (!parts.Add(part)) throw new InvalidDataException("Duplicate sheet part.");
            book.Sheets.Add(new Sheet(name) { Part = part, State = (string)item.Attribute("state") ?? "visible" });
        }
    }

    static void LoadStyles(XElement styles, Book book, HashSet<string> dates)
    {
        XNamespace ns = styles.Name.Namespace;
        var dateIds = new HashSet<int>();
        foreach (var fmt in styles.Descendants(ns + "numFmt"))
        {
            string code = (string)fmt.Attribute("formatCode") ?? "";
            string stripped = Regex.Replace(code, @"""[^""]*""|\\.|\[[^\]]*\]", "",
                RegexOptions.None, TimeSpan.FromMilliseconds(100)).ToLowerInvariant();
            if (stripped.IndexOfAny(new[] { 'y', 'd', 'h', 's' }) >= 0)
                dateIds.Add((int?)fmt.Attribute("numFmtId") ?? -1);
        }
        foreach (var xf in styles.Element(ns + "cellXfs")?.Elements(ns + "xf") ?? Enumerable.Empty<XElement>())
        {
            int id = (int?)xf.Attribute("numFmtId") ?? 0;
            if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) ||
                (id >= 50 && id <= 58) || dateIds.Contains(id))
                dates.Add(book.Styles.ToString(CultureInfo.InvariantCulture));
            book.Styles++;
        }
    }

    static string RichText(XElement root)
    {
        if (root == null) return "";
        XNamespace ns = root.Name.Namespace;
        string text = string.Concat(root.Elements().Where(x => x.Name == ns + "t" || x.Name == ns + "r")
            .Select(x => x.Name == ns + "t" ? x.Value : x.Element(ns + "t")?.Value ?? ""));
        if (text.IndexOf('_') < 0) return text;
        return Escaped.Replace(text, m => ((char)int.Parse(m.Value.Substring(2, 4), NumberStyles.HexNumber,
            CultureInfo.InvariantCulture)).ToString());
    }

    static int Column(string reference, int next, int row)
    {
        if (reference == null && next < 16384) return next;
        if (string.IsNullOrEmpty(reference)) throw new InvalidDataException("Missing address.");
        int col = 0, i = 0;
        while (i < reference.Length && reference[i] >= 'A' && reference[i] <= 'Z')
        {
            col = col * 26 + reference[i++] - 'A' + 1;
            if (col > 16384) throw new InvalidDataException("Column out of range.");
        }
        if (col <= next || !int.TryParse(reference.Substring(i), NumberStyles.None, CultureInfo.InvariantCulture, out int r) || r != row)
            throw new InvalidDataException("Invalid cell address.");
        return col - 1;
    }

    static void LoadSheet(ZipArchiveEntry entry, Book book, Sheet sheet, Budget budget,
        HashSet<string> dates, List<string> strings, CancellationToken token, bool recover)
    {
        using var reader = Xml(entry, token);
        if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "worksheet")
            throw new InvalidDataException("Missing worksheet.");
        string ns = reader.NamespaceURI;
        int lost = 0, merged = 0;
        bool data = false;
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.NamespaceURI != ns) continue;
            if (reader.Depth == 1 && reader.LocalName == "sheetData") { data = true; continue; }
            if (reader.LocalName == "sheetProtection") book.Protected = true;
            if (reader.LocalName == "mergeCell") merged++;
            if (reader.LocalName == "col" && On(reader.GetAttribute("hidden")))
            {
                int min = XmlConvert.ToInt32(reader.GetAttribute("min") ?? "0");
                int max = XmlConvert.ToInt32(reader.GetAttribute("max") ?? "0");
                if (min < 1 || max < min || max > 16384) throw new InvalidDataException("Column range.");
                budget.Charge(16L * (max - min + 1));
                for (int c = min; c <= max; c++) sheet.HiddenColumns.Add(c - 1);
            }
            if (reader.Depth != 2 || reader.LocalName != "row" || !data) continue;
            token.ThrowIfCancellationRequested();
            var item = Element(reader);
            int rn = (int?)item.Attribute("r") ?? sheet.Rows.Count + 1;
            if (rn <= sheet.Rows.Count || rn > 1048576) throw new InvalidDataException("Row address.");
            budget.Charge(80L * (rn - sheet.Rows.Count));
            while (sheet.Rows.Count < rn - 1) sheet.Rows.Add(new Row());
            var row = new Row { Hidden = On((string)item.Attribute("hidden")) };
            int next = 0;
            var values = new List<string>();
            foreach (var cell in item.Elements(XName.Get("c", ns)))
            {
                int c = Column((string)cell.Attribute("r"), next, rn);
                budget.Charge(8L * (c - next) + 128);
                next = c + 1;
                while (values.Count < c) values.Add("");
                string type = (string)cell.Attribute("t") ?? "n";
                string style = (string)cell.Attribute("s");
                string formula = cell.Element(XName.Get("f", ns))?.Value;
                string value = cell.Element(XName.Get("v", ns))?.Value ?? "";
                if (type == "s")
                {
                    if (int.TryParse(value, out int index) && index >= 0 && index < strings.Count) value = strings[index];
                    else if (!recover) throw new InvalidDataException("Shared string index.");
                    else { lost++; book.Recovered = true; value = ""; }
                }
                else if (type == "inlineStr") value = RichText(cell.Element(XName.Get("is", ns)));
                if (type != "s") budget.Charge(2L * value.Length);
                if (formula != null) budget.Charge(2L * formula.Length);
                if (style != null && formula == null && value.Length == 0) book.BlankStyled++;
                values.Add(value);
                row.SetInfo(c, new CellInfo
                {
                    Type = type,
                    Style = style,
                    Formula = formula,
                    IsDate = type == "d" || (type == "n" && dates.Contains(style ?? "0"))
                });
            }
            row.Values = values.ToArray();
            sheet.Rows.Add(row);
        }
        if (!data) throw new InvalidDataException("Missing sheetData.");
        if (lost > 0) book.Notes.Add(Loc.T("io.lost", sheet.Name, lost));
        if (merged > 0) book.Notes.Add(Loc.T("io.merged", sheet.Name, merged));
    }
}
