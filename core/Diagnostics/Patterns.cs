using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelMedic
{
    public static partial class Doctor
    {
        static readonly Regex Quoted = Pattern(@"""(?:[^""]|"""")*""");
        static readonly Regex Cells = Pattern(@"(?<![\p{L}\d_.!$])(\$?[A-Z]{1,3})(\$?)([1-9][0-9]{0,6})(?![\p{L}\d_(.!])", RegexOptions.IgnoreCase);
        static readonly Regex SheetRef = Pattern(@"(?:'((?:[^']|'')+)'|([\p{L}\p{N}_\.]+))!");
        static readonly Regex External = Pattern(@"\[[^\]]+\][^!+*/^&=,;()]*!|\b(?:HYPERLINK|WEBSERVICE|RTD)\s*\(|\|[^!]*!", RegexOptions.IgnoreCase);

        static string Letters(int c)
        {
            var s = "";
            do { s = (char)('A' + c % 26) + s; c = c / 26 - 1; } while (c >= 0);
            return s;
        }

        // Restrict gap suggestions to arithmetic expressions with simple A1 references.
        // Do not generate a formula from strings, names, host links or a shared follower.
        static readonly Regex Arithmetic = Pattern(@"^[0-9A-Za-z$+*/^(). -]+$");
        static string Shift(string formula, int delta, int row)
        {
            if (string.IsNullOrEmpty(formula) || formula.Length > 1024 || !Arithmetic.IsMatch(formula)) return null;
            var clean = Cells.Replace(formula, "");
            foreach (var ch in clean) if (char.IsLetter(ch) || ch == '$') return null;
            bool invalid = false, relative = false;
            var shifted = Cells.Replace(formula, m =>
            {
                if (m.Groups[2].Length > 0) return m.Value;
                int from = int.Parse(m.Groups[3].Value, Inv);
                int to = from + delta;
                if (to < 1 || to > 1048576) invalid = true;
                if (from == row + 1) relative = true;
                return m.Groups[1].Value + to.ToString(Inv);
            });
            return relative && !invalid ? shifted : null;
        }

        sealed partial class Inspector
        {
            void CheckFormula(int r, int c, CellInfo info, string cached)
            {
                var f = info.Formula;
                if (info.Type == "e") Add("FormulaError", "formula", "error", r, c,
                    details: cached.Length <= 18 && cached.StartsWith("#", StringComparison.Ordinal) ? cached : null);
                if (f == null) return;
                if (cached.Length == 0)
                    Add(info.Type == "str" ? "FormulaBlank" : "FormulaCache", "formula", "info", r, c);
                if (f.Length == 0) return;
                var body = Quoted.Replace(f, "\"\"");
                if (body.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0)
                    Add("BrokenRef", "formula", "error", r, c);
                if (External.IsMatch(body)) Add("ExternalRef", "formula", "warning", r, c);
                else if (body.IndexOf('!') >= 0)
                {
                    foreach (Match m in SheetRef.Matches(body))
                    {
                        var name = m.Groups[1].Success ? m.Groups[1].Value.Replace("''", "'") : m.Groups[2].Value;
                        if (name.Equals("REF", StringComparison.OrdinalIgnoreCase) || !book.Sheets.TrueForAll(s =>
                                !string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase))) continue;
                        Add("MissingSheet", "formula", "warning", r, c);
                        break;
                    }
                }
                string col = Letters(c);
                foreach (Match m in Cells.Matches(body))
                {
                    if (m.Groups[1].Value.TrimStart('$').Equals(col, StringComparison.OrdinalIgnoreCase) &&
                        int.Parse(m.Groups[3].Value, Inv) == r + 1)
                    {
                        Add("Circular", "formula", "suspect", r, c);
                        break;
                    }
                }
                if (r > first && r + 1 < rows.Count && rows[r - 1].Info(c)?.Formula != null && rows[r + 1].Info(c)?.Formula != null)
                    CheckGap(r, c);
            }

            void CheckGap(int r, int c)
            {
                var above = Shift(rows[r - 1].Info(c)?.Formula, 1, r - 1);
                if (above == null || rows[r].Info(c)?.Formula == above ||
                    above != Shift(rows[r + 1].Info(c)?.Formula, -1, r + 1)) return;
                Add("FormulaGap", "formula", "suspect", r, c, details: "≈ " + above);
            }

            readonly Dictionary<string, (int sheet, int row)> exact = new Dictionary<string, (int, int)>();
            readonly Dictionary<string, (int sheet, int row)> likely = new Dictionary<string, (int, int)>();

            void ResetDuplicates()
            {
                exact.Clear();
                likely.Clear();
                remaining += indexBytes;
                indexBytes = 0;
            }

            // Token-level key for review only. Never applied to the user's cell text.
            static string Approximate(string value, bool ignoreCase)
            {
                const string Cyrillic = "АВЕКМНОРСТХІавекмнорстхі";
                const string Latin = "ABEKMHOPCTXIabekmhopctxi";
                var word = new StringBuilder();
                var words = new List<string>();
                if (ignoreCase) value = value.ToUpperInvariant();
                foreach (char ch in value)
                {
                    if (char.IsLetterOrDigit(ch))
                    {
                        int i = Cyrillic.IndexOf(ch);
                        word.Append(i < 0 ? ch : Latin[i]);
                    }
                    else if (word.Length > 0)
                    {
                        words.Add(word.ToString());
                        word.Clear();
                    }
                }
                if (word.Length > 0) words.Add(word.ToString());
                words.Sort(StringComparer.Ordinal);
                return string.Join(" ", words);
            }

            string Key(Row row, bool fuzzy, out bool letters)
            {
                var builder = new StringBuilder();
                letters = false;
                var keys = options.Keys;
                bool selected = keys?.Length > 0;
                int count = selected ? keys.Length : row.Values.Length;
                // Missing trailing fields compare equal to explicit empty text cells.
                if (!selected)
                    while (count > 0 && row[count - 1].Length == 0 && row.Info(count - 1)?.Formula == null) count--;
                bool any = false;
                for (int k = 0; k < count; k++)
                {
                    int c = selected ? keys[k] : k;
                    if ((k & 1023) == 0) token.ThrowIfCancellationRequested();
                    var info = row.Info(c);
                    var v = info?.Formula == null ? row[c] : "=" + info.Formula;
                    if (!string.IsNullOrWhiteSpace(v)) any = true;
                    else if (selected) return null;
                    if (!fuzzy)
                    {
                        builder.Append(info?.Formula != null ? 'f' : info?.Type == "n" ? 'n' :
                            info?.Type == "e" ? 'e' : info?.Type == "b" ? 'b' : 's');
                    }
                    else
                    {
                        if (v.Length > 256 || info?.Formula != null) return null;
                        bool word = false;
                        foreach (var ch in v) if (char.IsLetter(ch)) { word = true; break; }
                        letters |= word;
                        if (word && options.Fuzzy) v = Approximate(v, options.IgnoreCase);
                        else if (options.IgnoreCase) v = v.ToUpperInvariant();
                        if (options.IgnoreSpaces) v = v.Replace(" ", "").Replace("\u00A0", "").Replace("\t", "");
                    }
                    if (builder.Length + (long)v.Length > (remaining >> 3))
                        throw new System.IO.InvalidDataException(Loc.T("dx.capacity"));
                    builder.Append(v.Length).Append(':').Append(v);
                }
                return any ? builder.ToString() : null;
            }

            void CheckDuplicate(int r)
            {
                var key = Key(rows[r], false, out _);
                if (key == null) return;
                int c = options.Keys?.Length > 0 ? options.Keys[0] : 0;
                if (exact.TryGetValue(key, out var match))
                {
                    Add(options.Keys?.Length > 0 ? "DuplicateKey" : "Duplicate", "duplicate", "warning", r, c,
                        details: $"↔ {match.sheet + 1}!{Letters(c)}{match.row + 1}");
                    return;
                }
                Charge(112 + 2L * key.Length);
                indexBytes += 112 + 2L * key.Length;
                exact[key] = (index, r);
                if (!(options.Fuzzy || options.IgnoreCase || options.IgnoreSpaces)) return;
                var normalized = Key(rows[r], true, out var letters);
                if (normalized == null || (!letters && !options.IgnoreSpaces)) return;
                if (likely.TryGetValue(normalized, out match))
                    Add("Similar", "duplicate", "suspect", r, c, details: $"≈ {match.sheet + 1}!{Letters(c)}{match.row + 1}");
                else
                {
                    Charge(112 + 2L * normalized.Length);
                    indexBytes += 112 + 2L * normalized.Length;
                    likely[normalized] = (index, r);
                }
            }
        }
    }
}
