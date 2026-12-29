using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public static partial class Tables
{
    static readonly TimeSpan RegexLimit = TimeSpan.FromMilliseconds(250);
    static readonly Regex Separators = new(@"[^\S\r\n]+", RegexOptions.CultureInvariant, RegexLimit);

    static string Clean(string text)
    {
        string lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Normalize(NormalizationForm.FormC);
        var visible = new StringBuilder();
        foreach (char c in lines)
            if (c != '\u200B' && c != '\uFEFF' && (!char.IsControl(c) || char.IsWhiteSpace(c)))
                visible.Append(c);
        return Separators.Replace(visible.ToString(), " ").Trim();
    }

    static string Mask(string value)
    {
        int end = value.IndexOf('@');
        if (end < 1) end = value.Length;
        int first = StringInfo.GetNextTextElement(value).Length;
        string lead = first < end ? value.Substring(0, first) : "";
        return lead + "***" + value.Substring(end);
    }

    static Dictionary<string, string> DictionaryRules(TableOptions o)
    {
        var pairs = new Dictionary<string, string>();
        foreach (string line in (o.Value ?? "").Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
        {
            string[] fields = line.Split('\t');
            if (fields.Length != 2 || string.IsNullOrWhiteSpace(fields[0]) ||
                string.IsNullOrWhiteSpace(fields[1])) throw Error("badDictionary");
            string key = Normal(fields[0], o);
            if (pairs.ContainsKey(key)) throw Error("badDictionary");
            pairs.Add(key, fields[1]);
        }
        if (pairs.Count == 0) throw Error("badDictionary");
        return pairs;
    }

    static Func<string, string> TextEdit(TableOptions o, CancellationToken token)
    {
        string value = o.Value ?? "";
        switch (o.Operation)
        {
            case "upper": return x => x.ToUpperInvariant();
            case "lower": return x => x.ToLowerInvariant();
            case "capitalize":
                return x =>
                {
                    var first = StringInfo.GetNextTextElement(x);
                    return first.ToUpperInvariant() + x.Substring(first.Length);
                };
            case "trim": return x => x.Trim();
            case "clean": return Clean;
            case "clear": return x => "";
            case "mask": return Mask;
            case "alias":
                var names = new Dictionary<string, string>();
                return x =>
                {
                    if (!names.TryGetValue(x, out var name))
                    {
                        name = (value.Length > 0 ? value : "ID_") + (names.Count + 1).ToString("D4", Invariant);
                        names.Add(x, name);
                    }
                    return name;
                };
            case "dictionary":
                var rules = DictionaryRules(o);
                return x => rules.TryGetValue(Normal(x, o), out var updated) ? updated : x;
            case "replace":
            case "regex":
                if (string.IsNullOrEmpty(o.Find)) throw Error("needFind");
                bool regex = o.Operation == "regex";
                if (regex && (value.Contains("$'") || value.Contains("$" + (char)96) || value.Contains("$_")))
                    throw Error("unsafeRegex");
                var pattern = new Regex(regex ? o.Find : Regex.Escape(o.Find),
                    RegexOptions.CultureInvariant | (o.IgnoreCase ? RegexOptions.IgnoreCase : RegexOptions.None), RegexLimit);
                return x =>
                {
                    int length = x.Length;
                    string output = pattern.Replace(x, m =>
                    {
                        token.ThrowIfCancellationRequested();
                        string part = regex ? m.Result(value) : value;
                        length = checked(length + part.Length - m.Length);
                        if (length > 16 * 1024 * 1024) throw Error("largeText");
                        return part;
                    });
                    return output;
                };
            case "numbers":
            case "email":
            case "phone":
            case "date":
                string expression = o.Operation switch
                {
                    "numbers" => @"[+-]?\d+(?:[.,]\d+)?",
                    "email" => @"[\p{L}\d._%+-]+@[\p{L}\d.-]+\.[\p{L}]{2,}",
                    "phone" => @"(?<!\d)\+?\d(?:[\s()-]*\d){6,14}(?!\d)",
                    _ => @"\b(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[./-]\d{1,2}[./-]\d{4})\b"
                };
                var search = new Regex(expression, RegexOptions.CultureInvariant, RegexLimit);
                return x =>
                {
                    var match = search.Match(x);
                    return match.Success ? match.Value : x;
                };
            default: throw Error("badOperation");
        }
    }

    static bool Locked(Row row, int c) => row.Info(c)?.Formula != null || row.Info(c)?.Type == "e";
    static bool Present(Row row, int c) => Locked(row, c) || row[c].Length > 0;

    static string Statistic(List<Row> rows, int first, int col, string op, CancellationToken token)
    {
        var counts = new Dictionary<string, int>();
        var values = new List<decimal>();
        for (int r = first; r < rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = rows[r];
            if (Locked(row, col) || row[col] == "") continue;
            if (op == "mode")
            {
                counts.TryGetValue(row[col], out int current);
                counts[row[col]] = current + 1;
            }
            else
            {
                if (row.Info(col)?.IsDate == true || !Number(row[col], out decimal parsed)) throw Error("notNumeric");
                values.Add(parsed);
            }
        }
        if (op == "mode")
        {
            if (counts.Count == 0) throw Error("noData");
            int max = counts.Values.Max();
            var winner = counts.Where(p => p.Value == max).Take(2).ToArray();
            if (winner.Length != 1) throw Error("tiedMode");
            return winner[0].Key;
        }
        if (values.Count == 0) throw Error("noData");
        if (op == "mean") return values.Average().ToString(Invariant);
        values.Sort();
        int mid = values.Count / 2;
        decimal median = values.Count % 2 == 0 ? (values[mid - 1] + values[mid]) / 2m : values[mid];
        return median.ToString(Invariant);
    }

    static void Fill(List<Row> rows, int first, int[] cols, TableOptions o, CancellationToken token)
    {
        bool reverse = o.Operation == "up";
        bool numeric = o.Operation is "mean" or "median";
        if (o.Operation == "fill" && string.IsNullOrEmpty(o.Value)) throw Error("needValue");
        foreach (int col in cols)
        {
            string value = o.Operation switch
            {
                "fill" => o.Value,
                "down" or "up" => null,
                _ => Statistic(rows, first, col, o.Operation, token)
            };
            for (int r = reverse ? rows.Count - 1 : first; r >= first && r < rows.Count; r += reverse ? -1 : 1)
            {
                token.ThrowIfCancellationRequested();
                var row = rows[r];
                if (Locked(row, col))
                {
                    if (o.Operation is "down" or "up") value = null;
                    continue;
                }
                if (row[col].Length > 0)
                {
                    if (o.Operation is "down" or "up") value = row[col];
                }
                else if (value != null)
                {
                    row[col] = value;
                    if (numeric && value.Count(char.IsDigit) <= 15) row.Info(col).Type = "n";
                }
            }
        }
    }

    static void Deduplicate(Sheet sh, int first, int[] cols, TableOptions o, CancellationToken token)
    {
        var best = new Dictionary<string, int>();
        var drop = new HashSet<int>();
        bool full = string.IsNullOrWhiteSpace(o.Columns);
        int Filled(Row row)
        {
            int count = 0;
            for (int c = 0; c < row.Values.Length; c++)
                if (Present(row, c)) count++;
            return count;
        }
        for (int r = first; r < sh.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = sh.Rows[r];
            if (Enumerable.Range(0, row.Values.Length).Any(c => Locked(row, c))) continue;
            string key = Key(row, cols, o, allowEmpty: full, typed: true);
            if (key == null) continue;
            if (!best.TryGetValue(key, out int prior)) best.Add(key, r);
            else if (o.Operation == "last" || o.Operation == "fullest" && Filled(row) > Filled(sh.Rows[prior]))
            {
                drop.Add(prior);
                best[key] = r;
            }
            else drop.Add(r);
        }
        sh.Rows = sh.Rows.Where((row, index) => !drop.Contains(index)).ToList();
    }

    static void DropEmptyColumns(Sheet sh, int[] cols, CancellationToken token)
    {
        var empty = new HashSet<int>(cols);
        foreach (Row row in sh.Rows)
        {
            token.ThrowIfCancellationRequested();
            for (int c = 0; c < row.Values.Length; c++)
                if (Present(row, c)) empty.Remove(c);
        }
        if (empty.Count == 0) return;
        int[] keep = Enumerable.Range(0, sh.Width).Where(c => !empty.Contains(c)).ToArray();
        sh.HiddenColumns = new HashSet<int>(Enumerable.Range(0, keep.Length).Where(i => sh.HiddenColumns.Contains(keep[i])));
        for (int r = 0; r < sh.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            Row old = sh.Rows[r];
            var replacement = new Row(keep.Select(c => old[c]).ToArray()) { Hidden = old.Hidden };
            for (int i = 0; i < keep.Length; i++) replacement.SetInfo(i, old.Info(keep[i]));
            sh.Rows[r] = replacement;
        }
    }

    static void AppendText(Sheet sh, int first, int[] cols, TableOptions o, CancellationToken token)
    {
        bool split = o.Operation == "splittext";
        if (split && cols.Length != 1) throw Error("oneColumn");
        if (split && string.IsNullOrEmpty(o.Find)) throw Error("needFind");
        if (!split && cols.Length < 2) throw Error("twoColumns");
        int start = sh.Width;
        int max = 0;
        for (int r = first; r < sh.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = sh.Rows[r];
            if (cols.Any(c => Locked(row, c))) continue;
            string[] parts = split ? row[cols[0]].Split(new[] { o.Find }, StringSplitOptions.None) :
                new[] { string.Join(o.Value ?? "", cols.Select(c => row[c])) };
            if (parts.Length > 16384 - start) throw Error("largeText");
            for (int i = 0; i < parts.Length; i++) row[start + i] = parts[i];
            max = Math.Max(max, parts.Length);
        }
        if (first == 1)
        {
            Row header = sh.Rows[0];
            for (int i = 0; i < max; i++)
                header[start + i] = Unique(header.Values, split ? T("table.part", i + 1) : T("table.joined"));
        }
    }

    // Build edits on detached sheets. Validation failure or cancellation leaves the caller's model intact.
    public static void Transform(Book book, TableOptions options, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        if (book.Protected || book.Signed) throw Error("protected");
        string op = options.Operation;
        bool privacy = op is "mask" or "alias" or "clear";
        bool fill = op is "mean" or "median" or "mode" or "up" or "down" or "fill";
        bool structure = op is "dedupe" or "last" or "fullest" or "emptyrows" or "emptycols" or "splittext" or "jointext";
        if ((privacy || fill) && string.IsNullOrWhiteSpace(options.Columns)) throw Error("badColumns");
        var edit = fill || structure ? null : TextEdit(options, token);
        int first = options.Headers ? 1 : 0;
        var pending = new Dictionary<int, Sheet>();
        foreach (int s in options.AllSheets ? Enumerable.Range(0, book.Sheets.Count) : new[] { options.Sheet })
        {
            token.ThrowIfCancellationRequested();
            var source = Select(book, s);
            int width = source.Width;
            if (width == 0) continue;
            int[] cols = Columns(options, width);
            var sheet = new Sheet(source.Name)
            {
                OriginalRows = source.OriginalRows,
                State = source.State,
                Part = source.Part,
                HiddenColumns = new HashSet<int>(source.HiddenColumns)
            };
            foreach (var row in source.Rows)
            {
                token.ThrowIfCancellationRequested();
                sheet.Rows.Add(row.Copy());
            }
            pending[s] = sheet;
            if (fill) Fill(sheet.Rows, first, cols, options, token);
            else if (op is "dedupe" or "last" or "fullest") Deduplicate(sheet, first, cols, options, token);
            else if (op == "emptyrows")
            {
                sheet.Rows = sheet.Rows.Where((row, r) =>
                {
                    token.ThrowIfCancellationRequested();
                    return r < first || Enumerable.Range(0, row.Values.Length).Any(c => Present(row, c));
                }).ToList();
            }
            else if (op == "emptycols") DropEmptyColumns(sheet, cols, token);
            else if (op is "splittext" or "jointext") AppendText(sheet, first, cols, options, token);
            else
            {
                for (int r = first; r < sheet.Rows.Count; r++)
                {
                    token.ThrowIfCancellationRequested();
                    var row = sheet.Rows[r];
                    foreach (int c in cols)
                    {
                        if (Locked(row, c))
                        {
                            if (privacy) throw Error("formulaPrivacy");
                            continue;
                        }
                        string text = row[c];
                        if (text.Length == 0) continue;
                        string result = edit(text);
                        if (result != text) row[c] = result;
                    }
                }
            }
        }
        if (pending.Count == 0) throw Error("noData");
        token.ThrowIfCancellationRequested();
        foreach (var pair in pending) book.Sheets[pair.Key] = pair.Value;
        if (structure || privacy) book.Rebuild = true;
    }
}
