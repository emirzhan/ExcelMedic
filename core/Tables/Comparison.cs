using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public static partial class Tables
{
    // Never interpret a padded identifier, exponent or grouping mark as an amount.
    static bool Number(string text, out decimal value)
    {
        value = 0;
        string digits = text.Trim().TrimStart('+', '-');
        if (digits.Length == 0 || digits.Length > 29 ||
            (digits.Length > 1 && digits[0] == '0' && char.IsDigit(digits[1]))) return false;
        return decimal.TryParse(text.Trim().Replace(',', '.'),
            NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, Invariant, out value);
    }

    static bool Near(decimal a, decimal b, decimal tolerance)
    {
        try { return Math.Abs(a - b) <= tolerance; }
        catch (OverflowException) { return false; }
    }

    static string Kind(CellInfo info)
    {
        if (info?.IsDate == true) return "dateType";
        return info?.Type switch
        {
            "n" => "number",
            "b" => "boolean",
            "e" => "error",
            "d" => "dateType",
            _ => "text"
        };
    }

    static bool SameCell(Row a, int ca, Row b, int cb, TableOptions o)
    {
        if (a.Info(ca)?.Formula != b.Info(cb)?.Formula || Kind(a.Info(ca)) != Kind(b.Info(cb))) return false;
        string oldValue = Normal(a[ca], o);
        string newValue = Normal(b[cb], o);
        return oldValue == newValue || (o.Tolerance > 0m && Number(oldValue, out decimal x) &&
            Number(newValue, out decimal y) && Near(x, y, o.Tolerance));
    }

    static decimal? Sum(Sheet sheet, int column, CancellationToken token)
    {
        bool found = false;
        decimal total = 0;
        for (int r = 1; r < sheet.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = sheet.Rows[r];
            if (row[column].Length == 0) continue;
            if (row.Info(column)?.IsDate == true || !Number(row[column], out decimal val)) return null;
            try { total += val; }
            catch (OverflowException) { return null; }
            found = true;
        }
        return found ? total : null;
    }

    static Dictionary<string, int> Index(Sheet sheet, int[] cols, TableOptions o, CancellationToken token)
    {
        var rows = new Dictionary<string, int>();
        for (int r = 1; r < sheet.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            string key = cols == null ? r.ToString(Invariant) : Key(sheet.Rows[r], cols, o);
            if (key == null || rows.ContainsKey(key)) throw Error("ambiguous");
            rows.Add(key, r);
        }
        return rows;
    }

    public static Book Compare(Book a, Book b, TableOptions options, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        if (options.Tolerance < 0m) throw Error("badTolerance");
        var left = new Input(a, Select(a, options.Sheet));
        var right = new Input(b, Select(b, options.OtherSheet));
        CheckCalendars(new[] { left, right }, token);
        var result = NewOutput("compare", out var report);
        report.Rows.Add(new Row(new[] { "change", "oldRow", "newRow", "column", "old", "new",
            "oldType", "newType", "oldFormula", "newFormula" }.Select(k => T("table." + k)).ToArray()));

        string Location(int index) => index < 0 ? "" : (index + 1).ToString(Invariant);
        void Record(string code, int r, int s, string column = "", string oldValue = "", string newValue = "",
            CellInfo before = null, CellInfo after = null)
        {
            report.Rows.Add(new Row(T("table." + code), Location(r), Location(s), column, oldValue, newValue,
                code == "changed" ? T("table." + Kind(before)) : "",
                code == "changed" ? T("table." + Kind(after)) : "",
                before?.Formula ?? "", after?.Formula ?? ""));
        }

        int[] key = string.IsNullOrWhiteSpace(options.Columns) ? null : Columns(options, left.ByName.Count);
        int[] mappedKey = key == null ? null : right.MatchKeys(left, key);
        var oldRows = Index(left.Sheet, key, options, token);
        var newRows = Index(right.Sheet, mappedKey, options, token);
        var shared = new List<(int oldCol, int newCol)>();
        for (int c = 0; c < left.ByName.Count; c++)
        {
            token.ThrowIfCancellationRequested();
            int d = right.Match(left.Header[c]);
            if (d < 0)
            {
                Record("removedColumn", 0, -1, left.Header[c], left.Header[c]);
                continue;
            }
            if (left.Header[c] != right.Header[d])
                Record("header", 0, 0, left.Header[c], left.Header[c], right.Header[d]);
            shared.Add((c, d));
        }
        for (int d = 0; d < right.ByName.Count; d++)
            if (left.Match(right.Header[d]) < 0)
                Record("addedColumn", -1, 0, right.Header[d], "", right.Header[d]);

        for (int r = 1; r < left.Sheet.Rows.Count; r++)
        {
            token.ThrowIfCancellationRequested();
            Row old = left.Sheet.Rows[r];
            string id = key == null ? r.ToString(Invariant) : Key(old, key, options);
            if (!newRows.TryGetValue(id, out int s))
            {
                Record("removed", r, -1);
                continue;
            }
            Row current = right.Sheet.Rows[s];
            bool changed = false;
            foreach (var (c, d) in shared)
            {
                if (SameCell(old, c, current, d, options)) continue;
                changed = true;
                Record("changed", r, s, left.Header[c], old[c], current[d], old.Info(c), current.Info(d));
            }
            if (!changed && shared.Count > 0) Record("same", r, s);
        }
        for (int s = 1; s < right.Sheet.Rows.Count; s++)
        {
            token.ThrowIfCancellationRequested();
            string id = key == null ? s.ToString(Invariant) : Key(right.Sheet.Rows[s], mappedKey, options);
            if (!oldRows.ContainsKey(id)) Record("added", -1, s);
        }

        foreach (var (c, d) in shared)
        {
            if (key?.Contains(c) == true) continue;
            if (Sum(left.Sheet, c, token) is decimal first && Sum(right.Sheet, d, token) is decimal second &&
                !Near(first, second, options.Tolerance))
                Record("total", -1, -1, left.Header[c], first.ToString(Invariant), second.ToString(Invariant));
        }
        return result;
    }
}
