using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelMedic
{
    public static partial class Doctor
    {
        static Regex Pattern(string expression, RegexOptions options = RegexOptions.None) =>
            new Regex(expression, RegexOptions.CultureInvariant | options, TimeSpan.FromMilliseconds(150));

        static readonly Regex Identifier = Pattern(
            @"(?:\b(?:id|iin|bin|sku|iban|bic|ic|swift|tel|zip|ean|iin|upc|code|num|inn|nif|ssn|ok|idn|iin|бик|жсн|бсн|инн|иин|бин|кпп|кнп|кбе|окэд|кaто|като|нкз|сн|экжж|код)\b|barcode|phone|mobile|passport|contract|account|postal|post.?code|number|serial|identifier|card|[_ ]id$|id$|телефон|артикул|штрих|индекс|сч[её]т|паспорт|договор|карт[аы]|номер|код|байланыс|нөмір|шот|шарт|құжат|№)",
            RegexOptions.IgnoreCase);
        static readonly Regex NumericDate = Pattern(
            @"^([0-9]{1,4})([./-])([0-9]{1,2})\2([0-9]{1,4})(?:[ T]([0-9]{1,2}:[0-9]{2}(?::[0-9]{2})?))?$");
        static readonly Regex Real = Pattern(@"^([+-]?)([0-9][0-9., ]*)(?:[eE]([+-]?[0-9]{1,3}))?$");
        static readonly Regex Currency = Pattern(@"^(?:[$€₸₽£]|USD|KZT|EUR|RUB|руб\.?|тг\.?) *| *(?:[$€₸₽£]|USD|KZT|EUR|RUB|руб\.?|тг\.?)$",
            RegexOptions.IgnoreCase);
        static readonly string[] MonthFormats = { "d MMMM yyyy", "d MMM yyyy", "MMMM d, yyyy", "MMM d, yyyy", "d MMMM yyyy HH:mm", "d MMMM yyyy HH:mm:ss" };
        static readonly CultureInfo[] Cultures = { Inv, CultureInfo.GetCultureInfo("ru-RU"), CultureInfo.GetCultureInfo("kk-KZ") };

        static bool IsNullLiteral(string v) => v.Length <= 10 &&
            (string.Equals(v, "NULL", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(v, "N/A", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(v, "NA", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(v, "н/д", StringComparison.OrdinalIgnoreCase));

        public static bool IsIdentifier(string header) =>
            !string.IsNullOrEmpty(header) && Identifier.IsMatch(header.Replace('_', ' '));

        // Preserve paragraph boundaries, zero-width joiners, all Kazakh letters and case.
        public static string Clean(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            bool unicode = false, dirty = text[0] == ' ' || text[text.Length - 1] == ' ';
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                unicode |= ch >= 128;
                dirty |= (ch == ' ' && i > 0 && text[i - 1] == ' ') || ch < 32 ||
                         (ch >= 127 && (char.IsWhiteSpace(ch) || char.IsControl(ch) || ch == '\u200B' || ch == '\uFEFF'));
            }
            if (!dirty) return unicode ? text.Normalize(NormalizationForm.FormC) : text;
            var b = new StringBuilder(text.Length);
            bool space = false;
            for (int i = 0; i < text.Length; i++)
            {
                var ch = text[i];
                if (ch == '\n' || ch == '\r')
                {
                    if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                    b.Append('\n');
                    space = false;
                }
                else if (char.IsWhiteSpace(ch)) space = b.Length > 0 && b[b.Length - 1] != '\n';
                else if (!char.IsControl(ch) && ch != '\u200B' && ch != '\uFEFF')
                {
                    if (space) b.Append(' ');
                    b.Append(ch);
                    space = false;
                }
            }
            return unicode ? b.ToString().Normalize(NormalizationForm.FormC) : b.ToString();
        }

        public static bool TrySerial(decimal n, bool date1904, out DateTime date)
        {
            date = default;
            if (n < 0 || n >= 2958466m || (!date1904 && (n < 1 || decimal.Truncate(n) == 60))) return false;
            var origin = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31);
            if (!date1904 && n >= 61m) n -= 1m;
            try { date = origin.AddTicks(decimal.ToInt64(decimal.Round(n * TimeSpan.TicksPerDay))); return true; }
            catch (ArgumentOutOfRangeException) { return false; }
        }

        enum DateKind { Other, Valid, Ambiguous, Invalid }

        static DateKind ParseDate(string v, string order, out DateTime value, out bool hasTime)
        {
            value = default;
            hasTime = false;
            if (v.Length < 8 || v.Length > 64) return DateKind.Other;
            if (v.Length > 4 && (v[1] == '/' || v[1] == '.' || v[1] == '-' ||
                                 v[2] == '/' || v[2] == '.' || v[2] == '-' || v[4] == '-' || v[4] == '/'))
            {
                var m = NumericDate.Match(v);
                if (m.Success)
                {
                    if (m.Groups[1].Length != 4 && m.Groups[4].Length != 4) return DateKind.Other;
                    int a = int.Parse(m.Groups[1].Value, Inv), b = int.Parse(m.Groups[3].Value, Inv), c = int.Parse(m.Groups[4].Value, Inv);
                    int day, month, year;
                    if (m.Groups[1].Length == 4) { year = a; month = b; day = c; }
                    else
                    {
                        year = c;
                        if (m.Groups[2].Value == ".") { day = a; month = b; }
                        else if (order == "mdy" || (order != "dmy" && b > 12))
                        { day = b; month = a; }
                        else
                        {
                            if (order != "dmy" && a >= 1 && a <= 12 && b >= 1 && b <= 12 && a != b && year != 0)
                                return DateKind.Ambiguous;
                            day = a; month = b;
                        }
                    }
                    if (year < 1 || day < 1 || month < 1 || month > 12 || day > DateTime.DaysInMonth(year, month))
                        return DateKind.Invalid;
                    value = new DateTime(year, month, day);
                    if (m.Groups[5].Success)
                    {
                        hasTime = true;
                        if (!DateTime.TryParseExact(m.Groups[5].Value, new[] { "H:mm", "H:mm:ss" }, Inv, DateTimeStyles.None, out var time))
                            return DateKind.Invalid;
                        value = value.Add(time.TimeOfDay);
                    }
                    return DateKind.Valid;
                }
            }
            if (v.IndexOf(' ') < 1 || !v.Any(char.IsLetter) || !v.Any(char.IsDigit)) return DateKind.Other;
            foreach (var culture in Cultures)
                if (DateTime.TryParseExact(v, MonthFormats, culture, DateTimeStyles.None, out value))
                {
                    hasTime = v.Contains(":");
                    return DateKind.Valid;
                }
            return DateKind.Other;
        }

        enum NumericKind { Other, Valid, Ambiguous, Identifier, Precision }

        // Infer separators only when the interpretation is unique. Limit conversions to
        // representable values. Decimal.TryParse alone silently rounds long mantissas.
        static NumericKind ParseNumeric(string v, string separator, out decimal number)
        {
            number = 0;
            if (v.Length == 0 || v.Length > 96) return NumericKind.Other;
            char start = v[0];
            if (start >= '0' && start <= '9' && v.All(ch => ch >= '0' && ch <= '9'))
            {
                if (start == '0' && v.Length > 1) return NumericKind.Identifier;
                if (v.Length > 15) return NumericKind.Precision;
                if (v.Length >= 10) return NumericKind.Identifier;
                number = decimal.Parse(v, NumberStyles.None, Inv);
                return NumericKind.Valid;
            }
            if (!v.Any(char.IsDigit)) return NumericKind.Other;
            if (v.IndexOfAny(Symbols) >= 0 || char.IsLetter(start) || char.IsLetter(v[v.Length - 1]) || v.EndsWith(".", StringComparison.Ordinal))
                v = Currency.Replace(v, "");
            bool negative = v.StartsWith("(", StringComparison.Ordinal) && v.EndsWith(")", StringComparison.Ordinal);
            if (negative) v = Currency.Replace(v.Substring(1, v.Length - 2).Trim(), "");
            bool percent = v.EndsWith("%", StringComparison.Ordinal);
            if (percent) v = v.Substring(0, v.Length - 1).TrimEnd();
            var m = Real.Match(v);
            if (!m.Success || (negative && m.Groups[1].Length != 0)) return NumericKind.Other;
            var body = m.Groups[2].Value;
            var exp = m.Groups[3].Value;
            var comma = body.LastIndexOf(',');
            var dot = body.LastIndexOf('.');
            int pos = Math.Max(comma, dot);
            if (pos >= 0)
            {
                char sep = body[pos];
                if (separator == "," || separator == ".") pos = body.LastIndexOf(separator[0]);
                else if (body.IndexOf(sep) != pos) pos = -1;
                else if ((comma < 0 || dot < 0) && pos > 0 && pos <= 3 && body.Length - pos == 4 && body[0] != '0' && body.IndexOf(' ') < 0)
                    return NumericKind.Ambiguous;
            }
            string whole = pos < 0 ? body : body.Substring(0, pos);
            string fraction = pos < 0 ? "" : body.Substring(pos + 1);
            if (pos >= 0 && (fraction.Length == 0 || !fraction.All(char.IsDigit) || whole.Contains(body[pos]))) return NumericKind.Other;
            int groupPos = whole.IndexOfAny(Groups);
            if (groupPos >= 0)
            {
                var chunks = whole.Split(whole[groupPos]);
                if (groupPos == 0 || groupPos > 3 || chunks.Skip(1).Any(c => c.Length != 3)) return NumericKind.Other;
                whole = string.Concat(chunks);
            }
            if (!whole.All(char.IsDigit)) return NumericKind.Other;
            if (whole.Length > 1 && whole[0] == '0') return NumericKind.Identifier;
            if (whole.Length >= 10 && pos < 0 && !percent && !negative && exp == "") return NumericKind.Identifier;
            if ((whole + fraction).TrimStart('0').Length > 15) return NumericKind.Precision;
            var canonical = (negative ? "-" : m.Groups[1].Value) + whole + (pos >= 0 ? "." + fraction : "");
            if (exp != "") canonical += "E" + exp;
            int scale = fraction.Length + (percent ? 2 : 0) - (exp == "" ? 0 : int.Parse(exp, Inv));
            if (scale > 28 || !decimal.TryParse(canonical, NumberStyles.Float, Inv, out number)) return NumericKind.Precision;
            if (percent) number /= 100m;
            return NumericKind.Valid;
        }

        static readonly char[] Groups = { '.', ',', ' ' };
        static readonly char[] Symbols = { '$', '€', '₸', '₽', '£' };

        readonly struct Sample
        {
            public readonly int Row;
            public readonly decimal Value;
            public Sample(int row, decimal value) { Row = row; Value = value; }
        }

        sealed partial class Inspector
        {
            // Type flags: text, number, date, Boolean.
            int CheckValue(int r, int c, CellInfo info, string v, List<Sample>[] profiles)
            {
                if (info?.IsDate == true)
                {
                    if (info.Type != "d" && (!decimal.TryParse(v, NumberStyles.Float, Inv, out decimal serial) ||
                        !TrySerial(serial, book.Date1904, out _)))
                        Add("ExcelDate", "date", "suspect", r, c);
                    return 4;
                }
                if (info?.Type == "n")
                {
                    if (v.Length > 15 && v.Count(char.IsDigit) > 15 && v.IndexOf('.') < 0)
                        Add("Precision", "number", "warning", r, c);
                    if (!ids[c] && decimal.TryParse(v, NumberStyles.Float, Inv, out var amount)) SampleValue(r, c, amount, profiles);
                    return 2;
                }
                var clean = Clean(v);
                if (clean != v)
                {
                    // Leading zeroes, control characters and unusual spacing in IDs can carry meaning.
                    bool minimal = !ids[c] && clean.Length > 0 && clean == v.Trim(' ') && !v.Contains("\n");
                    Add("Spaces", "text", "tip", r, c, clean.Length == 0 ? null : clean, minimal);
                }
                bool latin = false, cyrillic = false;
                foreach (char ch in clean)
                {
                    if (ch >= 'A' && ch <= 'Z' || ch >= 'a' && ch <= 'z') latin = true;
                    if (ch >= '\u0400' && ch <= '\u052F') cyrillic = true;
                    if (latin && cyrillic) { Add("Scripts", "text", "suspect", r, c); break; }
                    if (!char.IsLetter(ch)) latin = cyrillic = false;
                }
                if (ids[c] || clean.Length == 0) return 1;
                switch (ParseDate(clean, options.DateOrder, out var date, out var time))
                {
                    case DateKind.Ambiguous: Add("AmbiguousDate", "date", "warning", r, c); return 4;
                    case DateKind.Invalid: Add("InvalidDate", "date", "error", r, c); return 4;
                    case DateKind.Valid:
                        string iso = date.ToString(time ? "yyyy-MM-dd HH:mm:ss" : "yyyy-MM-dd", Inv);
                        if (clean == v && clean != iso) Add("DateText", "date", "tip", r, c, iso);
                        return 4;
                }
                switch (ParseNumeric(clean, options.DecimalSeparator, out var n))
                {
                    case NumericKind.Precision: Add("Precision", "number", "warning", r, c); return 1;
                    case NumericKind.Ambiguous: Add("AmbiguousNumber", "number", "warning", r, c); return 2;
                    case NumericKind.Valid:
                        SampleValue(r, c, n, profiles);
                        string text = n.ToString(Inv);
                        if (clean == v && (text != clean || info != null))
                            Add("NumberText", "number", "tip", r, c, text);
                        return 2;
                    default: return 1;
                }
            }

            void SampleValue(int r, int c, decimal n, List<Sample>[] profiles)
            {
                if (options.Anomalies && !disabled.Contains("anomaly"))
                {
                    Charge(48);
                    (profiles[c] ??= new List<Sample>()).Add(new Sample(r, n));
                }
            }

            void CheckOutliers(int c, List<Sample> samples)
            {
                samples.Sort((a, b) => a.Value.CompareTo(b.Value));
                decimal q1 = samples[(samples.Count - 1) / 4].Value;
                decimal q3 = samples[(int)((samples.Count - 1L) * 3 / 4)].Value;
                // Double fences avoid overflowing when comparing extreme decimal values.
                double d = 1.5d * ((double)q3 - (double)q1);
                foreach (var s in samples)
                {
                    token.ThrowIfCancellationRequested();
                    if ((double)s.Value < (double)q1 - d || (double)s.Value > (double)q3 + d)
                        Add("Outlier", "anomaly", "suspect", s.Row, c, details: $"Q1={q1.ToString(Inv)}, Q3={q3.ToString(Inv)}");
                }
            }
        }
    }
}
