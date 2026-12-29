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
    static void ReadOds(Book book, CancellationToken token)
    {
        using var file = File.OpenRead(book.Source);
        using var archive = new ZipArchive(file, ZipArchiveMode.Read);
        ValidateZip(archive, token);
        var content = archive.GetEntry("content.xml") ?? throw new InvalidDataException("content.xml");
        using var reader = Xml(content, token);
        XNamespace table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        var budget = new Budget();
        Sheet sheet = null;
        int depth = -1;
        int Repeat(XElement element, string attr)
        {
            int repeat = (int?)element.Attribute(table + attr) ?? 1;
            if (repeat < 1) throw new InvalidDataException(attr);
            return repeat;
        }
        while (reader.Read())
        {
            if (reader.NamespaceURI != table.NamespaceName) continue;
            if (reader.LocalName == "table" && reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth)
            {
                sheet = null;
                continue;
            }
            if (reader.NodeType != XmlNodeType.Element) continue;
            if (reader.LocalName == "table")
            {
                if (sheet != null) throw new InvalidDataException("Nested tables.");
                sheet = new Sheet(reader.GetAttribute("name", table.NamespaceName) ?? "Sheet" + (book.Sheets.Count + 1));
                book.Sheets.Add(sheet);
                depth = reader.Depth;
                if (reader.IsEmptyElement) sheet = null;
            }
            else if (sheet != null && reader.LocalName == "table-row")
            {
                XElement item = Element(reader);
                int rows = Repeat(item, "number-rows-repeated");
                var values = new List<string>();
                var row = new Row { Hidden = (string)item.Attribute(table + "visibility") == "collapse" };
                long cost = 100;
                foreach (var cell in item.Elements().Where(e => e.Name == table + "table-cell" || e.Name == table + "covered-table-cell"))
                {
                    int count = Repeat(cell, "number-columns-repeated");
                    if (count > 1048576 - values.Count) throw new InvalidDataException("ODS column expansion.");
                    string type = (string)cell.Attribute(office + "value-type");
                    string formula = (string)cell.Attribute(table + "formula");
                    if (formula?.StartsWith("of:=", StringComparison.Ordinal) == true) formula = formula.Substring(4);
                    foreach (var el in cell.Descendants(text + "s").ToList())
                    {
                        int spaces = (int?)el.Attribute(text + "c") ?? 1;
                        if (spaces < 1 || spaces > MaxField) throw new InvalidDataException("ODS text expansion.");
                        budget.Charge(spaces * 2L);
                        el.ReplaceWith(new XText(new string(' ', spaces)));
                    }
                    foreach (var el in cell.Descendants(text + "tab").ToList()) el.ReplaceWith(new XText("\t"));
                    foreach (var el in cell.Descendants(text + "line-break").ToList()) el.ReplaceWith(new XText("\n"));
                    string value = (string)cell.Attribute(office + "value") ?? (string)cell.Attribute(office + "date-value")
                        ?? (string)cell.Attribute(office + "time-value") ?? (string)cell.Attribute(office + "boolean-value")
                        ?? (string)cell.Attribute(office + "string-value") ?? string.Join("\n", cell.Elements(text + "p").Select(p => p.Value));
                    bool meta = formula != null || type == "float" || type == "date" || type == "percentage" || type == "currency";
                    cost += (meta ? 160L : 8L) * count + value.Length * 2L;
                    if (cost > (1536L << 20) / rows) throw new InvalidDataException("ODS row expansion.");
                    for (int c = 0; c < count; c++)
                    {
                        if (meta) row.SetInfo(values.Count, new CellInfo
                        {
                            Type = type == "date" ? "d" : type == "string" ? "s" : "n",
                            IsDate = type == "date",
                            Formula = formula
                        });
                        values.Add(value);
                    }
                }
                budget.Charge(cost * rows);
                row.Values = values.ToArray();
                sheet.Rows.Add(row);
                for (int j = 1; j < rows; j++)
                {
                    token.ThrowIfCancellationRequested();
                    sheet.Rows.Add(row.Copy());
                }
            }
        }
        if (book.Sheets.Count == 0) throw new InvalidDataException("ODS spreadsheet.");
        book.Rebuild = true;
        book.Notes.Add(Loc.T("io.ods"));
    }

    // A small flat JSON reader avoids any runtime type resolution, object
    // instantiation or unbounded graph recursion on data supplied by a file.
    sealed class FlatJson
    {
        readonly TextReader reader;
        readonly Sheet sheet;
        readonly Budget budget = new Budget();
        readonly Dictionary<string, int> keys = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<string> headers = new List<string>();
        readonly CancellationToken token;
        bool? objects;
        bool nulls;
        static readonly Regex Number = new Regex(@"\A-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?\z",
            RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(200));

        public FlatJson(TextReader reader, Sheet sheet, CancellationToken token)
        {
            this.reader = reader;
            this.sheet = sheet;
            this.token = token;
        }

        static InvalidDataException Invalid() => new InvalidDataException(Loc.T("io.json"));
        void White(bool lines = true)
        {
            while (reader.Peek() == ' ' || reader.Peek() == '\t' || (lines && (reader.Peek() == '\r' || reader.Peek() == '\n')))
                reader.Read();
        }

        bool Take(char c)
        {
            if (reader.Peek() != c) return false;
            reader.Read();
            return true;
        }

        void Need(char c)
        {
            if (!Take(c)) throw Invalid();
        }

        string String()
        {
            Need('"');
            var value = new StringBuilder();
            while (!Take('"'))
            {
                int ch = reader.Read();
                if (ch < 32 || value.Length >= MaxField) throw Invalid();
                if (ch == '\\')
                {
                    ch = reader.Read();
                    if (ch == 'u')
                    {
                        int code = 0;
                        for (int i = 0; i < 4; i++)
                        {
                            int d = "0123456789abcdef".IndexOf(char.ToLowerInvariant((char)reader.Read()));
                            if (d < 0) throw Invalid();
                            code = code * 16 + d;
                        }
                        ch = code;
                    }
                    else
                    {
                        int index = "\"\\/bfnrt".IndexOf((char)ch);
                        if (index < 0) throw Invalid();
                        ch = "\"\\/\b\f\n\r\t"[index];
                    }
                }
                value.Append((char)ch);
            }
            string result = value.ToString();
            new UTF8Encoding(false, true).GetByteCount(result);
            budget.Charge(40L + result.Length * 2L);
            return result;
        }

        string Value()
        {
            if (reader.Peek() == '"') return String();
            var word = new StringBuilder();
            while (reader.Peek() >= 0 && " \r\n\t,]}".IndexOf((char)reader.Peek()) < 0)
            {
                if (word.Length > 512) throw Invalid();
                word.Append((char)reader.Read());
            }
            string value = word.ToString();
            if (value == "null") { nulls = true; return ""; }
            if (value != "true" && value != "false" && !Number.IsMatch(value)) throw Invalid();
            budget.Charge(40L + value.Length * 2L);
            return value;
        }

        void Record(bool array)
        {
            token.ThrowIfCancellationRequested();
            bool obj = Take('{');
            if (!obj) Need('[');
            if (objects != null && obj != objects) throw Invalid();
            objects = obj;
            char close = obj ? '}' : ']';
            var values = new List<string>();
            White(array);
            if (!Take(close))
            {
                while (true)
                {
                    int col = values.Count;
                    if (obj)
                    {
                        string key = String();
                        if (!keys.TryGetValue(key, out col))
                        {
                            keys.Add(key, col = headers.Count);
                            headers.Add(key);
                            budget.Charge(100L);
                        }
                        White(array);
                        Need(':');
                        White(array);
                    }
                    if (col >= 1048576) throw Invalid();
                    if (col >= values.Count) budget.Charge(12L * (col - values.Count + 1));
                    while (values.Count <= col) values.Add(null);
                    if (values[col] != null) throw Invalid();
                    values[col] = Value();
                    White(array);
                    if (Take(close)) break;
                    Need(',');
                    White(array);
                }
            }
            budget.Charge(80);
            sheet.Rows.Add(new Row(values.ToArray()));
        }

        public bool Read(bool array)
        {
            White();
            if (array)
            {
                Need('[');
                White();
                if (!Take(']'))
                {
                    while (true)
                    {
                        Record(true);
                        White();
                        if (Take(']')) break;
                        Need(',');
                        White();
                    }
                }
                White();
                if (reader.Peek() >= 0) throw Invalid();
            }
            else
            {
                while (reader.Peek() >= 0)
                {
                    Record(false);
                    White(false);
                    if (reader.Peek() >= 0 && !Take('\n') && !Take('\r')) throw Invalid();
                    White();
                }
            }
            if (objects == true) sheet.Rows.Insert(0, new Row(headers.ToArray()));
            return nulls;
        }
    }

    static void ReadJson(Book book, CancellationToken token)
    {
        using var reader = new StreamReader(book.Source, new UTF8Encoding(false, true), true);
        var sheet = new Sheet("Data");
        var json = new FlatJson(reader, sheet, token);
        if (json.Read(Path.GetExtension(book.Source).Equals(".json", StringComparison.OrdinalIgnoreCase)))
            book.Notes.Add(Loc.T("io.nulls"));
        book.Sheets.Add(sheet);
    }

    static void SaveJson(Sheet sheet, string path, CancellationToken token)
    {
        bool array = Path.GetExtension(path).Equals(".json", StringComparison.OrdinalIgnoreCase);
        WriteNew(path, stream =>
        {
            using var writer = new StreamWriter(stream, new UTF8Encoding(false, true), 65536, true);
            if (array) writer.WriteLine("[");
            for (int r = 0; r < sheet.Rows.Count; r++)
            {
                token.ThrowIfCancellationRequested();
                Row row = sheet.Rows[r];
                writer.Write('[');
                for (int c = 0; c < row.Values.Length; c++)
                {
                    if (c > 0) writer.Write(',');
                    writer.Write('"');
                    foreach (char ch in Plain(row, c))
                    {
                        if (ch == '"' || ch == '\\') writer.Write('\\');
                        if (ch < ' ') writer.Write("\\u" + ((int)ch).ToString("x4"));
                        else writer.Write(ch);
                    }
                    writer.Write('"');
                }
                writer.Write(']');
                if (array && r + 1 < sheet.Rows.Count) writer.Write(',');
                writer.WriteLine();
            }
            if (array) writer.WriteLine("]");
        }, temp =>
        {
            var copy = Open(temp, token).Sheets[0];
            if (copy.Rows.Count != sheet.Rows.Count) throw new InvalidDataException(Loc.T("io.layout"));
            for (int r = 0; r < sheet.Rows.Count; r++)
            {
                var row = sheet.Rows[r];
                if (row.Values.Length != copy.Rows[r].Values.Length) throw new InvalidDataException(Loc.T("io.layout"));
                for (int c = 0; c < row.Values.Length; c++)
                    if (Plain(row, c) != copy.Rows[r][c]) throw new InvalidDataException(Loc.T("io.layout"));
            }
        }, token);
    }
}
