using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace ExcelMedic;

public static partial class Files
{
    static readonly XmlWriterSettings XmlOut = new XmlWriterSettings
    {
        Encoding = new UTF8Encoding(false, true),
        NewLineHandling = NewLineHandling.Entitize,
        CloseOutput = true
    };

    static XmlWriter Writer(ZipArchive zip, string part)
        => XmlWriter.Create(zip.CreateEntry(part, CompressionLevel.Optimal).Open(), XmlOut);

    static string Address(int row, int col)
    {
        string letters = "";
        for (int n = col + 1; n > 0; n = (n - 1) / 26)
            letters = (char)('A' + (n - 1) % 26) + letters;
        return letters + row.ToString(CultureInfo.InvariantCulture);
    }

    static void SaveOfficeXml(Book book, string path, CancellationToken token, bool keep)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in book.Sheets)
        {
            if (string.IsNullOrWhiteSpace(sheet.Name) || sheet.Name.Length > 31 ||
                sheet.Name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) >= 0 ||
                !names.Add(sheet.Name)) throw new InvalidDataException(Loc.T("io.name"));
            if (sheet.Rows.Count > 1048576 || sheet.Width > 16384)
                throw new InvalidDataException(Loc.T("io.split"));
            if (keep && sheet.Rows.Count != sheet.OriginalRows) throw new InvalidOperationException(Loc.T("io.layout"));
        }

        WriteNew(path, stream =>
        {
            using var output = new ZipArchive(stream, ZipArchiveMode.Create, true);
            if (!keep)
            {
                CreatePackage(output, book, token);
                return;
            }

            using var input = File.OpenRead(book.Source);
            if (Stamp(input, token) != book.SourceStamp) throw new IOException(Loc.T("io.changed"));
            using var zip = new ZipArchive(input, ZipArchiveMode.Read);
            ValidateZip(zip, token);
            var sheets = book.Sheets.ToDictionary(s => s.Part);
            var modified = new HashSet<string>();
            foreach (var s in book.Sheets)
                foreach (var row in s.Rows)
                {
                    token.ThrowIfCancellationRequested();
                    if (Changed(row)) { modified.Add(s.Part); break; }
                }
            foreach (var entry in zip.Entries)
            {
                if (modified.Contains(entry.FullName)) PatchSheet(entry, output, sheets[entry.FullName], token);
                else if (entry.FullName == "xl/workbook.xml" && modified.Count > 0)
                {
                    var wb = SmallPart(zip, entry.FullName, token);
                    var calc = wb.Element(wb.Name.Namespace + "calcPr");
                    if (calc == null) CopyMember(entry, output, token);
                    else
                    {
                        calc.SetAttributeValue("fullCalcOnLoad", "1");
                        calc.SetAttributeValue("forceFullCalc", "1");
                        using var writer = Writer(output, entry.FullName);
                        wb.WriteTo(writer);
                    }
                }
                else CopyMember(entry, output, token);
            }
        }, temp => VerifyBook(book, Open(temp, token), keep, token), token);
    }

    static bool Changed(Row row)
    {
        for (int c = 0; c < row.Values.Length; c++)
            if (row.Info(c)?.Changed == true) return true;
        return false;
    }

    static void VerifyBook(Book original, Book copy, bool keep, CancellationToken token)
    {
        if (original.Sheets.Count != copy.Sheets.Count) throw new InvalidDataException(Loc.T("io.layout"));
        for (int i = 0; i < original.Sheets.Count; i++)
        {
            Sheet a = original.Sheets[i], b = copy.Sheets[i];
            if (a.Name != b.Name || a.Rows.Count != b.Rows.Count || (keep && a.State != b.State))
                throw new InvalidDataException(Loc.T("io.layout"));
            for (int r = 0; r < a.Rows.Count; r++)
            {
                token.ThrowIfCancellationRequested();
                var x = a.Rows[r];
                var y = b.Rows[r];
                int count = Math.Max(x.Values.Length, y.Values.Length);
                if (keep && x.Hidden != y.Hidden) throw new InvalidDataException(Loc.T("io.layout"));
                for (int c = 0; c < count; c++)
                {
                    string expected = keep ? x[c] : Plain(x, c);
                    if (expected != y[c] || (keep && (x.Info(c)?.Formula != y.Info(c)?.Formula ||
                        x.Info(c)?.Style != y.Info(c)?.Style)))
                        throw new InvalidDataException(Loc.T("io.mismatch", a.Name, Address(r + 1, c)));
                }
            }
        }
    }

    static void PatchSheet(ZipArchiveEntry entry, ZipArchive target, Sheet sheet, CancellationToken token)
    {
        using var reader = Xml(entry, token);
        using var writer = Writer(target, sheet.Part);
        reader.MoveToContent();
        writer.WriteStartDocument();
        CopyStart(reader, writer);
        string ns = reader.NamespaceURI;
        reader.Read();
        int previous = 0;
        while (!reader.EOF)
        {
            token.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheetData" && reader.NamespaceURI == ns)
            {
                if (reader.IsEmptyElement) { writer.WriteNode(reader, true); continue; }
                CopyStart(reader, writer);
                reader.Read();
                while (!(reader.NodeType == XmlNodeType.EndElement && reader.Depth == 1))
                {
                    if (reader.EOF) throw new InvalidDataException("sheetData");
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row" || reader.NamespaceURI != ns)
                    { writer.WriteNode(reader, true); continue; }
                    int number = XmlConvert.ToInt32(reader.GetAttribute("r") ?? XmlConvert.ToString(previous + 1));
                    for (int n = previous + 1; n < number; n++)
                    {
                        if (!Changed(sheet.Rows[n - 1])) continue;
                        var missing = new XElement(XName.Get("row", ns), new XAttribute("r", n));
                        PatchRow(missing, sheet.Rows[n - 1], n);
                        missing.WriteTo(writer);
                    }
                    previous = number;
                    var row = sheet.Rows[number - 1];
                    if (!Changed(row)) { writer.WriteNode(reader, true); continue; }
                    var node = Element(reader);
                    PatchRow(node, row, number);
                    node.WriteTo(writer);
                    reader.Read();
                }
                writer.WriteEndElement();
                reader.Read();
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == 0)
            {
                writer.WriteEndElement();
                reader.Read();
            }
            else writer.WriteNode(reader, true);
        }
    }

    static void CopyStart(XmlReader reader, XmlWriter writer)
    {
        writer.WriteStartElement(reader.Prefix, reader.LocalName, reader.NamespaceURI);
        writer.WriteAttributes(reader, true);
    }

    static void PatchRow(XElement node, Row row, int number)
    {
        XNamespace ns = node.Name.Namespace;
        var existing = new Dictionary<int, XElement>();
        int next = 0;
        foreach (var cell in node.Elements(ns + "c"))
        {
            int c = Column((string)cell.Attribute("r"), next, number);
            existing.Add(c, cell);
            next = c + 1;
        }
        XElement after = node.Element(ns + "extLst");
        for (int c = row.Values.Length - 1; c >= 0; c--)
        {
            bool present = existing.TryGetValue(c, out var cell);
            if (row.Info(c)?.Changed == true)
            {
                if (cell?.Element(ns + "f") != null) throw new InvalidOperationException(Loc.T("io.formula"));
                if (cell == null)
                {
                    cell = new XElement(ns + "c", new XAttribute("r", Address(number, c)));
                    if (after != null) after.AddBeforeSelf(cell);
                    else node.Add(cell);
                }
                cell.Elements(ns + "is").Remove();
                cell.Elements(ns + "v").Remove();
                bool numeric = row.Info(c).Type == "n";
                cell.SetAttributeValue("t", numeric ? "n" : "inlineStr");
                var content = numeric ? new XElement(ns + "v", Numeric(row[c])) :
                    new XElement(ns + "is", new XElement(ns + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
                        CellText(row[c])));
                cell.AddFirst(content);
            }
            if (present || cell != null) after = cell;
        }
    }

    static string Numeric(string text)
    {
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) ||
            double.IsNaN(n) || double.IsInfinity(n)) throw new InvalidDataException("Invalid numeric cell.");
        return text;
    }

    static readonly Regex Escaped = new Regex("_x[0-9A-Fa-f]{4}_", RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(300));
    static string CellText(string text)
    {
        if (text.Length > 32767) throw new InvalidDataException(Loc.T("io.long"));
        if (text.IndexOf('_') >= 0)
            text = Escaped.Replace(text, match => "_x005F_" + match.Value.Substring(1));
        if (text.Any(c => c < 32 && c != '\n' && c != '\t' && c != '\r'))
        {
            var buffer = new StringBuilder();
            foreach (char c in text)
                if (c < 32 && c != '\n' && c != '\t' && c != '\r') buffer.Append("_x" + ((int)c).ToString("X4") + "_");
                else buffer.Append(c);
            return buffer.ToString();
        }
        return text;
    }

    static void CreatePackage(ZipArchive zip, Book book, CancellationToken token)
    {
        XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        XNamespace rel = PackageRelations;
        XNamespace ns = Spreadsheet;
        XNamespace r = Relations;
        const string media = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        var types = new XElement(ct + "Types",
            new XElement(ct + "Default", new XAttribute("Extension", "rels"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            new XElement(ct + "Override", new XAttribute("PartName", "/xl/workbook.xml"),
                new XAttribute("ContentType", media + "sheet.main+xml")));
        XElement Link(string id, string role, string path) => new XElement(rel + "Relationship",
            new XAttribute("Id", id), new XAttribute("Type", Relations + "/" + role), new XAttribute("Target", path));
        var relations = new XElement(rel + "Relationships");
        var sheets = new XElement(ns + "sheets");
        var workbook = new XElement(ns + "workbook", new XAttribute(XNamespace.Xmlns + "r", r),
            new XElement(ns + "workbookPr", new XAttribute("date1904", book.Date1904)), sheets);
        for (int i = 0; i < book.Sheets.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var sheet = book.Sheets[i];
            string id = "rId" + (i + 1);
            string path = "worksheets/sheet" + (i + 1) + ".xml";
            types.Add(new XElement(ct + "Override", new XAttribute("PartName", "/xl/" + path),
                new XAttribute("ContentType", media + "worksheet+xml")));
            relations.Add(Link(id, "worksheet", path));
            sheets.Add(new XElement(ns + "sheet", new XAttribute("name", sheet.Name),
                new XAttribute("sheetId", i + 1), new XAttribute(r + "id", id)));
            using var writer = Writer(zip, "xl/" + path);
            writer.WriteStartElement("worksheet", Spreadsheet);
            writer.WriteStartElement("sheetData", Spreadsheet);
            for (int j = 0; j < sheet.Rows.Count; j++)
            {
                token.ThrowIfCancellationRequested();
                var row = sheet.Rows[j];
                writer.WriteStartElement("row", Spreadsheet);
                writer.WriteAttributeString("r", XmlConvert.ToString(j + 1));
                for (int c = 0; c < row.Values.Length; c++)
                {
                    var info = row.Info(c);
                    string text = Plain(row, c);
                    bool numeric = info?.Type == "n" && info.Formula == null && text.Length > 0 && !info.IsDate;
                    bool boolean = info?.Type == "b" && info.Formula == null && (text == "0" || text == "1");
                    writer.WriteStartElement("c", Spreadsheet);
                    writer.WriteAttributeString("r", Address(j + 1, c));
                    writer.WriteAttributeString("t", numeric ? "n" : boolean ? "b" : "inlineStr");
                    if (numeric || boolean) writer.WriteElementString("v", Spreadsheet, numeric ? Numeric(text) : text);
                    else
                    {
                        writer.WriteStartElement("is", Spreadsheet);
                        writer.WriteStartElement("t", Spreadsheet);
                        writer.WriteAttributeString("xml", "space", XNamespace.Xml.NamespaceName, "preserve");
                        writer.WriteString(CellText(text));
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                writer.WriteEndElement();
            }
            writer.WriteEndElement();
            writer.WriteEndElement();
        }
        void Part(string name, XElement node)
        {
            using var xml = Writer(zip, name);
            node.WriteTo(xml);
        }
        Part("_rels/.rels", new XElement(rel + "Relationships", Link("rId1", "officeDocument", "xl/workbook.xml")));
        Part("[Content_Types].xml", types);
        Part("xl/workbook.xml", workbook);
        Part("xl/_rels/workbook.xml.rels", relations);
    }

    public static long Optimize(string source, string path, CancellationToken token = default)
    {
        if (!Path.GetExtension(source).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ||
            !Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException(".xlsx");
        var original = Open(source, token);
        if (original.Signed || original.Rebuild) throw new InvalidOperationException(Loc.T("io.signed"));
        WriteNew(path, stream =>
        {
            using var input = File.OpenRead(source);
            if (Stamp(input, token) != original.SourceStamp) throw new IOException(Loc.T("io.changed"));
            using var zip = new ZipArchive(input, ZipArchiveMode.Read);
            ValidateZip(zip, token);
            using var output = new ZipArchive(stream, ZipArchiveMode.Create, true);
            foreach (var entry in zip.Entries) CopyMember(entry, output, token);
        }, temp => VerifyBook(original, Open(temp, token), true, token), token);
        return new FileInfo(path).Length;
    }
}
