using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace ExcelMedic
{
    public static partial class Doctor
    {
        public static readonly string[] Operators =
        {
            "eq", "ne", "gt", "ge", "lt", "le", "contains", "lacks", "starts", "ends", "empty", "required",
            "unique", "regex", "in", "notin", "between", "integer", "sequence", "noOverlap"
        };

        static bool Twelve(string text) => text.Length == 12 && text.All(c => c >= '0' && c <= '9');

        public static bool ValidIin(string text)
        {
            if (text == null || !Twelve(text)) return false;
            for (int start = 0; start <= 2; start += 2)
            {
                int sum = 0;
                for (int i = 0; i < 11; i++) sum += (text[i] - '0') * (1 + ((i + start) % 11));
                if (sum % 11 < 10) return text[11] - '0' == sum % 11;
            }
            return false;
        }

        static readonly Regex KzBank = Pattern("^KZ[0-9]{5}[0-9A-Z]{13}$");
        static readonly Regex Phone = Pattern(@"^(?:\+?7|8)?[0-9]{10}$");

        public static bool ValidKzIban(string value)
        {
            if (value == null) return false;
            var text = value.Replace(" ", "").ToUpperInvariant();
            if (text.Length != 20 || !KzBank.IsMatch(text)) return false;
            int remainder = 0;
            foreach (var ch in text.Substring(4) + text.Substring(0, 4))
                remainder = ch <= '9' ? (10 * remainder + ch - '0') % 97 : (100 * remainder + ch - 'A' + 10) % 97;
            return remainder == 1;
        }

        sealed partial class Inspector
        {
            void CheckKazakhstan(int r, int c, string v)
            {
                string h = headers[c].ToUpperInvariant();
                switch (h)
                {
                    case "ИИН":
                    case "ЖСН":
                    case "IIN":
                        if (!ValidIin(v)) Add("Iin", "rule", "error", r, c);
                        break;
                    case "БИН":
                    case "БСН":
                    case "BIN":
                        if (!Twelve(v) || int.Parse(v.Substring(2, 2), Inv) < 1 || int.Parse(v.Substring(2, 2), Inv) > 12 ||
                            v[4] < '4' || "0124".IndexOf(v[5]) < 0)
                            Add("Bin", "rule", "warning", r, c);
                        break;
                    case "IBAN":
                    case "ИИК":
                    case "ЖСК":
                        if (!ValidKzIban(v)) Add("Iban", "rule", "error", r, c);
                        break;
                    case "ТЕЛЕФОН":
                    case "PHONE":
                    case "ТЕЛЕФОН НӨМІРІ":
                        if (!Phone.IsMatch(v.Replace("-", "").Replace(" ", "").Replace("(", "").Replace(")", "").TrimEnd()))
                            Add("Phone", "rule", "warning", r, c);
                        break;
                }
            }

            int ColumnOf(string key)
            {
                if (string.IsNullOrWhiteSpace(key)) return -1;
                if (key[0] == '#' && int.TryParse(key.Substring(1), NumberStyles.None, Inv, out var n))
                    return n <= width && n >= 1 ? n - 1 : -1;
                int found = -1;
                for (int i = 0; i < width; i++)
                {
                    if (!key.Equals(headers[i], StringComparison.OrdinalIgnoreCase)) continue;
                    if (found >= 0) return -1;
                    found = i;
                }
                return found;
            }

            bool DateAt(string v, CellInfo info, out DateTime result)
            {
                if (info?.IsDate == true && info.Type != "d" && decimal.TryParse(v, NumberStyles.Float, Inv, out var n))
                    return TrySerial(n, book.Date1904, out result);
                return ParseDate(v, options.DateOrder, out result, out _) == DateKind.Valid;
            }

            bool NumericAt(string v, CellInfo info, out decimal n)
            {
                n = default;
                if (info?.IsDate == true) return false;
                if (info?.Type == "n") return decimal.TryParse(v, NumberStyles.Float, Inv, out n);
                return ParseNumeric(Clean(v), options.DecimalSeparator, out n) == NumericKind.Valid;
            }

            // An unordered pair fails ordered comparisons instead of falling back to lexicographic order.
            int? Compare(string a, CellInfo ai, string b, CellInfo bi)
            {
                if (NumericAt(a, ai, out var x) && NumericAt(b, bi, out var y)) return x.CompareTo(y);
                if (DateAt(a, ai, out var begin) && DateAt(b, bi, out var end)) return begin.CompareTo(end);
                return null;
            }

            Func<int, bool> Intervals(int c, string value)
            {
                var fields = value.Split('|');
                if (fields.Length > 2) return null;
                int e = ColumnOf(fields[0].TrimStart('@'));
                int g = fields.Length == 2 ? ColumnOf(fields[1].TrimStart('@')) : -1;
                if (e < 0 || (g < 0 && fields.Length == 2)) return null;
                var ranges = new List<(DateTime start, DateTime end, int row)>();
                var problems = new HashSet<int>();
                for (int r = first; r < rows.Count; r++)
                {
                    token.ThrowIfCancellationRequested();
                    var row = rows[r];
                    if (!DateAt(row[c], row.Info(c), out var start) || !DateAt(row[e], row.Info(e), out var end) ||
                        start > end || (g >= 0 && string.IsNullOrWhiteSpace(row[g]))) problems.Add(r);
                    else ranges.Add((start, end, r));
                }
                ranges.Sort((x, y) => x.start.CompareTo(y.start));
                var latest = new Dictionary<string, (DateTime end, int row)>();
                foreach (var item in ranges)
                {
                    token.ThrowIfCancellationRequested();
                    string group = g < 0 ? "" : rows[item.row][g];
                    if (latest.TryGetValue(group, out var last) && item.start <= last.end)
                    {
                        problems.Add(item.row);
                        problems.Add(last.row);
                        if (item.end <= last.end) continue;
                    }
                    latest[group] = (item.end, item.row);
                }
                return r => !problems.Contains(r);
            }

            Func<int, bool> Predicate(Rule rule, int c)
            {
                if (c < 0 || !Operators.Contains(rule.Op)) return null;
                string value = rule.Value ?? "";
                switch (rule.Op)
                {
                    case "regex":
                        if (value.Length == 0 || value.Length > 512) return null;
                        // Reject massive counted repetitions before the framework compiles them.
                        if (Pattern(@"\d{5,}(?:,?\d*)?\}").IsMatch(value)) return null;
                        Regex regex;
                        try { regex = Pattern(value); }
                        catch (ArgumentException) { return null; }
                        return r => regex.IsMatch(rows[r][c]);
                    case "in":
                    case "notin":
                        var entries = new HashSet<string>(value.Split('|'), StringComparer.Ordinal);
                        return r => entries.Contains(rows[r][c]) == (rule.Op == "in");
                    case "between":
                        var ends = value.Split('|');
                        if (ends.Length != 2) return null;
                        return r => Compare(rows[r][c], rows[r].Info(c), ends[0], null) >= 0 &&
                                    Compare(rows[r][c], rows[r].Info(c), ends[1], null) <= 0;
                    case "noOverlap": return Intervals(c, value);
                    case "unique":
                        var counts = new Dictionary<string, int>();
                        int group = value == "" ? -1 : ColumnOf(value.TrimStart('@'));
                        if (group < 0 && value.Length != 0) return null;
                        string KeyFor(Row row) => group < 0 ? row[c] : row[group].Length.ToString(Inv) + ":" + row[group] + row[c];
                        for (int r = first; r < rows.Count; r++)
                        {
                            token.ThrowIfCancellationRequested();
                            var key = KeyFor(rows[r]);
                            counts.TryGetValue(key, out var n);
                            counts[key] = n + 1;
                        }
                        return r => counts[KeyFor(rows[r])] == 1;
                    case "sequence":
                        return r => r == first || NumericAt(rows[r][c], rows[r].Info(c), out var n) &&
                            NumericAt(rows[r - 1][c], rows[r - 1].Info(c), out var previous) && previous != decimal.MaxValue && n == previous + 1;
                    case "empty": return r => string.IsNullOrWhiteSpace(rows[r][c]);
                    case "required": return r => !string.IsNullOrWhiteSpace(rows[r][c]) && !IsNullLiteral(rows[r][c]);
                    case "integer": return r => NumericAt(rows[r][c], rows[r].Info(c), out var x) && decimal.Truncate(x) == x;
                }
                int other = -1;
                if (value.StartsWith("@@", StringComparison.Ordinal)) value = value.Substring(1);
                else if (value.StartsWith("@", StringComparison.Ordinal))
                {
                    other = ColumnOf(value.Substring(1));
                    if (other < 0) return null;
                }
                return r =>
                {
                    var row = rows[r];
                    string a = row[c], b = other >= 0 ? row[other] : value;
                    switch (rule.Op)
                    {
                        case "eq": return a == b;
                        case "ne": return a != b;
                        case "contains": return a.Contains(b);
                        case "lacks": return !a.Contains(b);
                        case "starts": return a.StartsWith(b, StringComparison.Ordinal);
                        case "ends": return a.EndsWith(b, StringComparison.Ordinal);
                    }
                    int? comparison = Compare(a, row.Info(c), b, other < 0 ? null : row.Info(other));
                    switch (rule.Op)
                    {
                        case "gt": return comparison > 0;
                        case "ge": return comparison >= 0;
                        case "lt": return comparison < 0;
                        case "le": return comparison <= 0;
                        default: return false;
                    }
                };
            }

            void CheckRules()
            {
                if (options.Rules == null || options.Rules.Count == 0 || disabled.Contains("rule")) return;
                var grouped = options.Rules.Select((rule, ordinal) => (rule, ordinal))
                    .GroupBy(p => string.IsNullOrEmpty(p.rule?.Group) ? "$" + p.ordinal : "@" + p.rule.Group);
                foreach (var group in grouped)
                {
                    token.ThrowIfCancellationRequested();
                    int column = ColumnOf(group.First().rule?.Column);
                    var checks = new List<(bool negate, Func<int, bool> test)>();
                    bool invalid = false;
                    foreach (var pair in group)
                    {
                        var rule = pair.rule;
                        var predicate = rule == null ? null : Predicate(rule, ColumnOf(rule.Column));
                        if (predicate == null)
                        {
                            Add("RuleConfig", "rule", "error", 0, Math.Max(0, column), details: "№ " + (pair.ordinal + 1));
                            invalid = true;
                            break;
                        }
                        checks.Add((rule.Not, predicate));
                    }
                    if (invalid) continue;
                    var details = "№ " + string.Join(" / ", group.Select(p => (p.ordinal + 1).ToString(Inv)));
                    try
                    {
                        for (int r = first; r < rows.Count; r++)
                        {
                            token.ThrowIfCancellationRequested();
                            bool valid = false;
                            foreach (var check in checks)
                            {
                                if (check.test(r) != check.negate) { valid = true; break; }
                            }
                            if (!valid) Add("RuleFailed", "rule", "error", r, column, details: details);
                        }
                    }
                    catch (RegexMatchTimeoutException)
                    {
                        Add("RuleTimeout", "rule", "critical", 0, column, details: details);
                    }
                }
            }
        }
    }
}
