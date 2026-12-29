using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public sealed class TableOptions
{
    public string Operation { get; set; }
    public string Columns { get; set; }
    public string Find { get; set; }
    public string Value { get; set; }
    public bool Headers { get; set; } = true;
    public bool IgnoreCase { get; set; }
    public bool IgnoreSpaces { get; set; }
    public bool SourceColumns { get; set; }
    public bool AllSheets { get; set; }
    public decimal Tolerance { get; set; }
    public int Sheet { get; set; }
    public int OtherSheet { get; set; }
    public int Size { get; set; } = 1000;
}

public static partial class Tables
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    static InvalidOperationException Error(string key) => new(T("table." + key));

    static Sheet Select(Book book, int index)
    {
        if (index < 0 || index >= book.Sheets.Count) throw Error("noSheet");
        return book.Sheets[index];
    }

    static int[] Columns(TableOptions o, int width, bool defaultFirst = false)
    {
        if (width == 0) throw Error("noData");
        if (string.IsNullOrWhiteSpace(o.Columns))
            return defaultFirst ? new[] { 0 } : Enumerable.Range(0, width).ToArray();
        var result = new List<int>();
        var used = new HashSet<int>();
        foreach (var part in o.Columns.Split(',', ';'))
        {
            if (!int.TryParse(part.Trim(), NumberStyles.None, Invariant, out int number) ||
                number < 1 || number > width || !used.Add(number)) throw Error("badColumns");
            result.Add(number - 1);
        }
        return result.ToArray();
    }

    static string Normal(string value, TableOptions o)
    {
        if (o.IgnoreSpaces) value = string.Concat(value.Where(c => !char.IsWhiteSpace(c)));
        return o.IgnoreCase ? value.ToUpperInvariant() : value;
    }

    // Prefix lengths make a tuple unambiguous even if cells contain separators.
    // A match that removes a record must also preserve the source value's kind.
    // Comparison and join keys still match spellings across CSV and typed XLSX.
    static string Key(Row row, int[] cols, TableOptions o, bool allowEmpty = false, bool typed = false)
    {
        var result = new StringBuilder();
        foreach (int c in cols)
        {
            var v = Normal(row[c], o);
            if (!allowEmpty && string.IsNullOrWhiteSpace(v)) return null;
            if (typed)
            {
                var info = row.Info(c);
                if (info?.Formula != null)
                {
                    // A shared formula follower has no independent expression. Never
                    // infer equality from a potentially stale cached result alone.
                    if (info.Formula.Length == 0) return null;
                    result.Append('f').Append(info.Formula.Length).Append(':').Append(info.Formula);
                }
                result.Append(Kind(info)).Append(':');
            }
            result.Append(v.Length).Append(':').Append(v);
        }
        return result.ToString();
    }

    // The same serial can represent two different dates. Fail before any matching,
    // grouping or copying when source calendars differ and serial dates are present.
    static void CheckCalendars(IReadOnlyList<Input> inputs, CancellationToken token)
    {
        if (inputs.All(i => i.Book.Date1904 == inputs[0].Book.Date1904)) return;
        foreach (var input in inputs)
        {
            foreach (var row in input.Sheet.Rows)
            {
                token.ThrowIfCancellationRequested();
                for (int c = 0; c < row.Values.Length; c++)
                {
                    var info = row.Info(c);
                    if (info?.IsDate == true && info.Type != "d" && row[c].Length > 0)
                        throw Error("mixedCalendars");
                }
            }
        }
    }

    sealed class Input
    {
        public Book Book;
        public Sheet Sheet;
        public Row Header;
        public Dictionary<string, int> ByName = new(StringComparer.OrdinalIgnoreCase);

        public Input(Book book, Sheet sheet)
        {
            Book = book;
            Sheet = sheet;
            int width = sheet.Width;
            if (width == 0) throw Error("noData");
            Header = sheet.Rows[0];
            for (int c = 0; c < width; c++)
            {
                string label = Header[c].Trim();
                if (label.Length == 0 || ByName.ContainsKey(label) || Header.Info(c)?.Formula != null)
                    throw Error("badHeaders");
                ByName.Add(label, c);
            }
        }

        public int Match(string name) => ByName.TryGetValue(name.Trim(), out int index) ? index : -1;
        public int[] MatchKeys(Input left, int[] cols)
        {
            int[] mapped = cols.Select(c => Match(left.Header[c])).ToArray();
            if (mapped.Any(c => c < 0)) throw Error("missingKey");
            return mapped;
        }

        public string[] Trace(int r) => r < 1 ? new[] { "", "", "" } :
            new[] { Path.GetFileName(Book.Source ?? ""), Sheet.Name, (r + 1).ToString(Invariant) };
    }

    static void TraceHeaders(List<string> labels, string suffix)
    {
        foreach (string name in new[] { "file", "sheet", "row" })
            labels.Add(Unique(labels, T("table." + name) + suffix));
    }

    static string Unique(IEnumerable<string> labels, string desired)
    {
        var baseName = desired;
        for (int n = 2; labels.Contains(desired, StringComparer.OrdinalIgnoreCase); n++)
            desired = baseName + " (" + n.ToString(Invariant) + ")";
        return desired;
    }

    static Book NewOutput(string title, out Sheet sheet)
    {
        sheet = new Sheet(T("table." + title));
        return new Book { Rebuild = true, Sheets = { sheet } };
    }

    static void CopyData(Row source, int col, Row result, int destination)
    {
        var info = source.Info(col);
        // A relocated formula could point to unrelated cells. Match data-only XLSX export.
        result.Values[destination] = !string.IsNullOrEmpty(info?.Formula) ? "=" + info.Formula : source[col];
        if (info?.Formula == null && (info?.Type is "n" or "b" or "d" or "e"))
            result.SetInfo(destination, new CellInfo { Type = info.Type, IsDate = info.IsDate });
    }

    static Row DataRow(Row source)
    {
        var row = new Row(new string[source.Values.Length]);
        for (int c = 0; c < source.Values.Length; c++) CopyData(source, c, row, c);
        return row;
    }

    public static Book Merge(IEnumerable<Book> books, TableOptions options, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        var inputs = new List<Input>();
        foreach (var book in books)
        {
            token.ThrowIfCancellationRequested();
            if (options.AllSheets)
            {
                foreach (var sh in book.Sheets)
                    if (sh.Width > 0) inputs.Add(new Input(book, sh));
            }
            else inputs.Add(new Input(book, Select(book, inputs.Count == 0 ? options.Sheet : options.OtherSheet)));
        }
        if (inputs.Count == 0) throw Error("noData");
        CheckCalendars(inputs, token);
        if (options.Operation is null or "" or "union" or "unionall") return Append(inputs, options, token);
        if (options.Operation is not ("inner" or "left" or "right" or "full" or "anti")) throw Error("badOperation");
        if (inputs.Count != 2) throw Error("needTwo");
        return Join(inputs[0], inputs[1], options, token);
    }

    static Book Append(List<Input> sources, TableOptions o, CancellationToken token)
    {
        var book = NewOutput("merged", out var sheet);
        book.Date1904 = sources[0].Book.Date1904;
        var labels = new List<string>();
        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var source in sources)
        {
            foreach (string name in source.Header.Values)
            {
                if (columns.ContainsKey(name.Trim())) continue;
                columns.Add(name.Trim(), labels.Count);
                labels.Add(name);
            }
        }
        int width = labels.Count;
        if (o.SourceColumns) TraceHeaders(labels, "");
        sheet.Rows.Add(new Row(labels.ToArray()));
        var used = o.Operation == "union" ? new HashSet<string>() : null;
        foreach (var source in sources)
        {
            var map = source.Header.Values.Select(s => columns[s.Trim()]).ToArray();
            // Map the unified schema back to original cells before CopyData turns
            // expressions into inert text. Index -1 denotes an absent column.
            var original = used == null ? null : Enumerable.Repeat(-1, width).ToArray();
            if (original != null)
                for (int c = 0; c < map.Length; c++) original[map[c]] = c;
            for (int r = 1; r < source.Sheet.Rows.Count; r++)
            {
                token.ThrowIfCancellationRequested();
                var row = source.Sheet.Rows[r];
                if (used != null)
                {
                    string key = Key(row, original, o, allowEmpty: true, typed: true);
                    if (key != null && !used.Add(key)) continue;
                }
                var values = new string[labels.Count];
                var output = new Row(values);
                for (int c = 0; c < map.Length; c++) CopyData(row, c, output, map[c]);
                if (o.SourceColumns) source.Trace(r).CopyTo(values, width);
                sheet.Rows.Add(output);
            }
        }
        return book;
    }

    static Book Join(Input a, Input b, TableOptions o, CancellationToken token)
    {
        int[] leftKeys = Columns(o, a.ByName.Count, true);
        int[] rightKeys = b.MatchKeys(a, leftKeys);
        bool anti = o.Operation == "anti";
        var labels = a.Header.Values.ToList();
        // Keep both keys so the original spelling and unmatched right rows remain intact.
        if (!anti)
            foreach (string name in b.Header.Values) labels.Add(Unique(labels, name));

        if (o.SourceColumns)
        {
            TraceHeaders(labels, " A");
            if (!anti) TraceHeaders(labels, " B");
        }
        var result = NewOutput("merged", out var sheet);
        result.Date1904 = a.Book.Date1904;
        sheet.Rows.Add(new Row(labels.ToArray()));
        void Emit(int left, int right)
        {
            token.ThrowIfCancellationRequested();
            string[] values = new string[labels.Count];
            var row = new Row(values);
            if (left > 0)
                for (int x = 0; x < a.ByName.Count; x++) CopyData(a.Sheet.Rows[left], x, row, x);
            if (right > 0 && !anti)
                for (int x = 0; x < b.ByName.Count; x++) CopyData(b.Sheet.Rows[right], x, row, a.ByName.Count + x);
            int c = a.ByName.Count + (anti ? 0 : b.ByName.Count);
            if (o.SourceColumns)
            {
                a.Trace(left).CopyTo(values, c);
                if (!anti) b.Trace(right).CopyTo(values, c + 3);
            }
            sheet.Rows.Add(row);
        }

        var byKey = new Dictionary<string, List<int>>();
        var used = new bool[b.Sheet.Rows.Count];
        for (int j = 1; j < used.Length; j++)
        {
            token.ThrowIfCancellationRequested();
            string key = Key(b.Sheet.Rows[j], rightKeys, o);
            if (key == null) continue;
            if (!byKey.TryGetValue(key, out var bucket)) byKey.Add(key, bucket = new List<int>());
            bucket.Add(j);
        }
        for (int i = 1; i < a.Sheet.Rows.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            string key = Key(a.Sheet.Rows[i], leftKeys, o);
            if (key == null || !byKey.TryGetValue(key, out var bucket))
            {
                if (o.Operation is "left" or "full" or "anti") Emit(i, -1);
                continue;
            }
            if (anti) continue;
            if (bucket.Count > 1 && used[bucket[0]]) throw Error("many");
            foreach (int j in bucket)
            {
                used[j] = true;
                Emit(i, j);
            }
        }
        if (o.Operation is "right" or "full")
            for (int j = 1; j < used.Length; j++)
                if (!used[j]) Emit(-1, j);
        return result;
    }

    static string SheetName(string value, HashSet<string> used)
    {
        string stem = new string(value.Select(c => char.IsControl(c) || ":\\/?*[]".Contains(c) ? '_' : c).ToArray())
            .Trim().Trim('\'');
        if (string.IsNullOrWhiteSpace(stem)) stem = T("table.empty");
        if (stem.Equals("History", StringComparison.OrdinalIgnoreCase)) stem += "_";
        for (int n = 1; ; n++)
        {
            string suffix = n == 1 ? "" : " (" + n.ToString(Invariant) + ")";
            int length = Math.Min(stem.Length, 31 - suffix.Length);
            if (char.IsHighSurrogate(stem[length - 1])) length--;
            string name = stem.Substring(0, length).TrimEnd('\'') + suffix;
            if (used.Add(name)) return name;
        }
    }

    static string Month(string text, bool serial, bool date1904)
    {
        if (serial && decimal.TryParse(text, NumberStyles.Float, Invariant, out decimal day))
        {
            if (!Doctor.TrySerial(day, date1904, out var date)) throw Error("badDate");
            return date.ToString("yyyy-MM", Invariant);
        }
        if (DateTime.TryParseExact(text.Trim(), new[] { "yyyy-MM-dd", "d.M.yyyy", "yyyy-MM" },
            Invariant, DateTimeStyles.None, out DateTime parsed)) return parsed.ToString("yyyy-MM", Invariant);
        throw Error("badDate");
    }

    public static Book Split(Book book, TableOptions options, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        var sheet = Select(book, options.Sheet);
        if (sheet.Rows.Count < 2 || sheet.Width == 0) throw Error("noData");
        string op = options.Operation ?? "rows";
        if (op is not ("rows" or "month" or "value")) throw Error("badOperation");
        if (op == "rows" && options.Size <= 0) throw Error("badSize");
        int[] cols = op == "rows" ? new[] { 0 } : Columns(options, sheet.Width, true);
        if (cols.Length != 1) throw Error("oneColumn");
        int col = cols[0];
        var result = new Book { Rebuild = true, Date1904 = book.Date1904 };
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var groups = new Dictionary<string, Sheet>();
        for (int r = 1; r < sheet.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = sheet.Rows[r];
            string value = op switch
            {
                "rows" => T("table.part", 1 + (r - 1) / options.Size),
                "month" => Month(row[col], row.Info(col)?.IsDate == true, book.Date1904),
                _ => row[col]
            };
            string key = Normal(value, options);
            if (!groups.TryGetValue(key, out var output))
            {
                output = new Sheet(SheetName(value, used));
                output.Rows.Add(DataRow(sheet.Rows[0]));
                groups.Add(key, output);
                result.Sheets.Add(output);
            }
            output.Rows.Add(DataRow(row));
        }
        return result;
    }
}
