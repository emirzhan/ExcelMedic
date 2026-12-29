using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic
{
    public sealed class Options
    {
        public bool Headers { get; set; } = true;
        public bool Kazakhstan { get; set; }
        public bool Fuzzy { get; set; } = true;
        public bool IgnoreCase { get; set; } = true;
        public bool IgnoreSpaces { get; set; } = true;
        public bool AcrossSheets { get; set; }
        public bool Anomalies { get; set; } = true;
        public int[] Keys { get; set; }
        public string DateOrder { get; set; } = "auto";
        public string DecimalSeparator { get; set; } = "auto";
        public List<Rule> Rules { get; set; } = new List<Rule>();
        public Dictionary<string, int> Weights { get; set; } = new Dictionary<string, int>();
        public string[] Disabled { get; set; }
    }

    public sealed class Rule
    {
        public string Column { get; set; }
        public string Op { get; set; }
        public string Value { get; set; }
        public string Group { get; set; }
        public bool Not { get; set; }
    }

    public sealed class Diagnosis
    {
        public List<Issue> Issues { get; } = new List<Issue>();
        public int Score { get; internal set; }
        public long Filled { get; internal set; }
        public long Inspected { get; internal set; }
    }

    public sealed class Issue
    {
        public string Code { get; internal set; }
        public string Severity { get; internal set; }
        public string Category { get; internal set; }
        public int Sheet { get; internal set; }
        public int Row { get; internal set; }
        public int Column { get; internal set; }
        public string Before { get; internal set; }
        public string After { get; internal set; }
        public string Details { get; internal set; }
        public bool Safe { get; internal set; }
        public long Sequence { get; internal set; }
        public string Id => $"{Sheet + 1}.{Row + 1}.{Column + 1}.{Code}.{Sequence}";
        public string Description => T("dx." + Code) + (string.IsNullOrEmpty(Details) ? "" : " · " + Details);
        public string Advice => T("advice." + Code);
        public string Risk => T(After == null ? "dx.manual" : Safe ? "dx.low" : "dx.review");
    }

    public static partial class Doctor
    {
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
        static readonly Dictionary<string, int> SeverityWeights = new Dictionary<string, int>
        {
            ["critical"] = 100,
            ["error"] = 85,
            ["warning"] = 50,
            ["suspect"] = 30,
            ["tip"] = 15,
            ["info"] = 0
        };

        public static Diagnosis Scan(Book book, Options options = null, CancellationToken token = default,
            Action<long, long> progress = null)
        {
            var scan = new Inspector(book, options ?? new Options(), token, progress);
            return scan.Inspect();
        }

        // Applied only to the working copy. Refuse stale previews before changing any cells.
        public static void Apply(Book book, IEnumerable<Issue> issues, CancellationToken token = default)
        {
            if (book.Protected || book.Signed) throw new InvalidOperationException(T("dx.protected"));
            var edits = new List<Issue>();
            var seen = new HashSet<(int sheet, int row, int col)>();
            foreach (var item in issues)
            {
                token.ThrowIfCancellationRequested();
                if (item.After == null) continue;
                var sheet = book.Sheets[item.Sheet];
                var row = sheet.Rows[item.Row];
                var info = row.Info(item.Column);
                if (info?.Formula != null || info?.Type == "e" || row[item.Column] != item.Before ||
                    !seen.Add((item.Sheet, item.Row, item.Column)))
                    throw new InvalidOperationException(T("dx.stale"));
                edits.Add(item);
            }
            foreach (var item in edits)
            {
                token.ThrowIfCancellationRequested();
                var row = book.Sheets[item.Sheet].Rows[item.Row];
                row[item.Column] = item.After;
                if (item.Code == "NumberText") row.Info(item.Column).Type = "n";
            }
        }

        sealed partial class Inspector
        {
            readonly Book book;
            readonly Options options;
            readonly CancellationToken token;
            readonly Action<long, long> progress;
            readonly long totalRows;
            long finishedRows;
            readonly Diagnosis result = new Diagnosis();
            readonly HashSet<string> disabled;
            readonly int first;
            long penalty;
            // Same working-set budget as the editable input model. Covers finding records,
            // normalized duplicate keys and samples. A refused scan never returns a partial score.
            long remaining = Environment.Is64BitProcess ? 1536L << 20 : 384L << 20;
            long indexBytes;

            void Charge(long bytes)
            {
                if (bytes < 0 || (remaining -= bytes) < 0) throw new InvalidDataException(T("dx.capacity"));
            }
            int index;
            int width;
            Sheet sheet;
            List<Row> rows;
            bool[] ids;
            string[] headers;

            public Inspector(Book book, Options options, CancellationToken token, Action<long, long> progress)
            {
                this.book = book ?? throw new ArgumentNullException(nameof(book));
                this.options = options;
                this.token = token;
                this.progress = progress;
                totalRows = book.Sheets.Sum(s => (long)s.Rows.Count);
                disabled = new HashSet<string>(options.Disabled ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
                first = options.Headers ? 1 : 0;
            }

            void Add(string code, string category, string severity, int r, int c,
                     string after = null, bool safe = false, string details = null)
            {
                if (disabled.Contains(code) || disabled.Contains(category)) return;
                Charge(160L + 2L * (after?.Length ?? 0) + 2L * (details?.Length ?? 0));
                string before = "";
                if (r >= 0 && r < rows.Count && c >= 0)
                {
                    var row = rows[r];
                    var info = row.Info(c);
                    before = info?.Formula == null ? row[c] : "=" + info.Formula;
                    if (sheet.HiddenColumns.Contains(c) || row.Hidden ||
                        (!string.IsNullOrEmpty(sheet.State) && sheet.State != "visible") ||
                        info?.Formula != null || book.Protected || book.Signed || info?.Type == "e")
                        after = null;
                }
                result.Issues.Add(new Issue
                {
                    Sheet = index,
                    Row = r,
                    Column = c,
                    Code = code,
                    Category = category,
                    Severity = severity,
                    Before = before,
                    After = after,
                    Safe = safe && after != null,
                    Details = details,
                    Sequence = result.Issues.Count + 1L
                });
                int weight = SeverityWeights[severity];
                if (options.Weights != null && options.Weights.TryGetValue(severity, out int custom))
                    weight = Math.Max(0, Math.Min(custom, 100));
                penalty += weight;
            }

            public Diagnosis Inspect()
            {
                token.ThrowIfCancellationRequested();
                for (index = 0; index < book.Sheets.Count; index++)
                {
                    sheet = book.Sheets[index];
                    rows = sheet.Rows;
                    width = sheet.Width;
                    var cells = Math.Max(1L, (long)width * rows.Count);
                    result.Inspected += cells;
                    if (rows.Count == 0 || width == 0)
                    {
                        Add("EmptySheet", "header", "warning", 0, 0);
                        finishedRows += rows.Count;
                        continue;
                    }
                    CheckColumns();
                    CheckRows();
                    CheckRules();
                    finishedRows += rows.Count;
                    progress?.Invoke(finishedRows, totalRows);
                }
                result.Score = result.Inspected == 0 ? 0 :
                    Math.Max(0, 100 - (int)Math.Min(100, Math.Ceiling((double)penalty / result.Inspected)));
                return result;
            }

            void CheckColumns()
            {
                ids = new bool[width];
                headers = new string[width];
                var distinct = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int c = 0; c < width; c++)
                {
                    token.ThrowIfCancellationRequested();
                    string h = headers[c] = first == 0 ? "" : Clean(rows[0][c]);
                    ids[c] = IsIdentifier(h);
                    if (first == 0) continue;
                    if (h.Length == 0) Add("HeaderMissing", "header", "warning", 0, c);
                    else if (!distinct.Add(h)) Add("HeaderDuplicate", "header", "error", 0, c);
                }
            }

            void CheckRows()
            {
                var present = new bool[width];
                var types = new int[width];
                var profiles = new List<Sample>[width];
                bool useKeys = (options.Keys ?? Array.Empty<int>()).All(k => k >= 0 && k < width);
                if (!useKeys) Add("KeyMissing", "duplicate", "error", 0, 0);
                if (!options.AcrossSheets) ResetDuplicates();
                for (int r = 0; r < rows.Count; r++)
                {
                    if ((r & 4095) == 0) progress?.Invoke(finishedRows + r, totalRows);
                    token.ThrowIfCancellationRequested();
                    var row = rows[r];
                    bool empty = true;
                    int limit = row.Values.Length;
                    if (limit == 0 && r >= first)
                    {
                        Add("EmptyRow", "missing", "tip", r, 0);
                        continue;
                    }
                    if (r > first && r + 1 < rows.Count)
                        limit = Math.Max(limit, Math.Min(rows[r - 1].Values.Length, rows[r + 1].Values.Length));
                    for (int c = 0; c < limit; c++)
                    {
                        var info = row.Info(c);
                        var v = row[c];
                        bool formula = info?.Formula != null;
                        if (formula || v.Length != 0)
                        {
                            empty = false;
                            result.Filled++;
                            if (r >= first) present[c] = true;
                        }
                        if (formula || info?.Type == "e")
                        {
                            CheckFormula(r, c, info, v);
                            continue;
                        }
                        if (r < first) continue;
                        if (r > first && r + 1 < rows.Count &&
                            rows[r - 1].Info(c)?.Formula != null && rows[r + 1].Info(c)?.Formula != null)
                            CheckGap(r, c);
                        if (v.Length == 0) continue;
                        if (string.IsNullOrWhiteSpace(v))
                        {
                            Add("Whitespace", "missing", "warning", r, c);
                            continue;
                        }
                        if (IsNullLiteral(v))
                        {
                            Add("NullLiteral", "missing", "suspect", r, c);
                            continue;
                        }
                        if (info?.Type == "b") { types[c] |= 8; continue; }
                        if (options.Kazakhstan) CheckKazakhstan(r, c, v);
                        types[c] |= CheckValue(r, c, info, v, profiles);
                    }
                    if (r < first) continue;
                    if (empty) Add("EmptyRow", "missing", "tip", r, 0);
                    else
                    {
                        if (useKeys && !disabled.Contains("duplicate")) CheckDuplicate(r);
                        // Blank cells are distinct from formulas with no stored result.
                        if (!disabled.Contains("missing") && !disabled.Contains("EmptyCell"))
                            for (int c = 0; c < width; c++)
                                if (row[c].Length == 0 && row.Info(c)?.Formula == null)
                                    Add("EmptyCell", "missing", "tip", r, c);
                    }
                }
                for (int c = 0; c < width; c++)
                {
                    token.ThrowIfCancellationRequested();
                    if (!present[c] && rows.Count > first) Add("EmptyColumn", "missing", "tip", 0, c);
                    int t = types[c];
                    if (!ids[c] && (t & (t - 1)) != 0) Add("MixedTypes", "anomaly", "suspect", 0, c);
                    if (profiles[c]?.Count >= 8) CheckOutliers(c, profiles[c]);
                }
            }
        }
    }
}
