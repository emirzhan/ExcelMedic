using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public sealed class Step
{
    public string Action { get; set; }
    public bool Enabled { get; set; } = true;
    public TableOptions Parameters { get; set; }
    public string Label => T(Action == "transform" ? "table." + Parameters.Operation : "ui." + Action);
}

public sealed class Recipe
{
    public int Version { get; set; } = 1;
    public Options Checks { get; set; } = new();
    public List<Step> Steps { get; set; } = new();

    public static readonly string[] Transforms =
        "trim clean upper lower capitalize replace regex dictionary numbers email phone date splittext jointext mask alias clear fill down up mean median mode emptyrows emptycols dedupe last fullest".Split(' ');

    static DataContractJsonSerializer Json() => new(typeof(Recipe), new DataContractJsonSerializerSettings
    { UseSimpleDictionaryFormat = true, MaxItemsInObjectGraph = 100000 });

    public void Save(string path)
    {
        Validate();
        Files.WriteNew(path, s => Json().WriteObject(s, this), tmp => Load(tmp));
    }

    public static Recipe Load(string path)
    {
        using var s = File.OpenRead(path);
        if (s.Length > 4 * 1024 * 1024) throw new InvalidDataException(T("ui.badRecipe"));
        var recipe = (Recipe)Json().ReadObject(s) ?? throw new InvalidDataException(T("ui.badRecipe"));
        recipe.Validate();
        return recipe;
    }

    public Recipe Copy()
    {
        using var s = new MemoryStream();
        Json().WriteObject(s, this);
        s.Position = 0;
        return (Recipe)Json().ReadObject(s);
    }

    public void Validate()
    {
        if (Version != 1 || Checks == null || Steps == null || Steps.Count > 1000 ||
            Checks.Rules == null || Checks.Rules.Any(r => r == null || string.IsNullOrWhiteSpace(r.Column) || string.IsNullOrWhiteSpace(r.Op)) ||
            Checks.Keys?.Any(i => i < 0 || i > 16383) == true ||
            Steps.Any(s => s == null || !(s.Action == "safe" || s.Action == "recommended" ||
                (s.Action == "transform" && Transforms.Contains(s.Parameters?.Operation)) ||
                (s.Action == "split" && new[] { "rows", "value", "month" }.Contains(s.Parameters?.Operation)))))
            throw new InvalidDataException(T("ui.badRecipe"));
    }

    public static IEnumerable<Issue> Fixes(Diagnosis scan, bool safe) =>
        scan.Issues.Where(i => i.After != null && (!safe || i.Safe))
        .GroupBy(i => (i.Sheet, i.Row, i.Column)).Select(g => g.OrderBy(i => i.Safe).First());

    // The caller owns the input. Nothing is committed until every enabled step has completed.
    public Book Preview(Book original, CancellationToken token = default, Action<string> progress = null)
    {
        Validate();
        var book = original.Copy(token);
        foreach (var step in Steps.Where(s => s.Enabled))
        {
            token.ThrowIfCancellationRequested();
            progress?.Invoke(step.Label);
            if (step.Action == "transform") Tables.Transform(book, step.Parameters, token);
            else if (step.Action == "split") book = Tables.Split(book, step.Parameters, token);
            else
            {
                var diagnosis = Doctor.Scan(book, Checks, token);
                Doctor.Apply(book, Fixes(diagnosis, step.Action == "safe"), token);
            }
        }
        return book;
    }
}

public sealed class Change
{
    public string Sheet { get; set; }
    public string Cell { get; set; }
    public string Before { get; set; }
    public string After { get; set; }
    public string Type { get; set; }
    public static string Letter(int col)
    {
        string s = "";
        for (; col >= 0; col = col / 26 - 1) s = (char)('A' + col % 26) + s;
        return s;
    }
    public static string Address(int row, int col) => (col < 0 ? "" : Letter(col)) + (row < 0 ? "" : (row + 1).ToString());
    public static string Display(Row row, int col)
    {
        if (row == null) return "";
        var f = row.Info(col)?.Formula;
        return f == null ? row[col] : "=" + f;
    }
    public static IEnumerable<Change> Diff(Book a, Book b, CancellationToken token = default)
    {
        for (int i = 0; i < Math.Max(a.Sheets.Count, b.Sheets.Count); i++)
        {
            var x = a.Sheets.ElementAtOrDefault(i);
            var y = b.Sheets.ElementAtOrDefault(i);
            string sheet = y?.Name ?? x.Name;
            if (x?.Name != y?.Name)
                yield return new Change { Sheet = sheet, Before = x?.Name, After = y?.Name, Type = T("ui.sheet") };
            for (int r = 0; r < Math.Max(x?.Rows.Count ?? 0, y?.Rows.Count ?? 0); r++)
            {
                token.ThrowIfCancellationRequested();
                var u = x?.Rows.ElementAtOrDefault(r);
                var v = y?.Rows.ElementAtOrDefault(r);
                int m = u?.Values.Length ?? 0, n = v?.Values.Length ?? 0;
                for (int c = 0; c < Math.Max(m, n); c++)
                {
                    var before = Display(u, c);
                    var after = Display(v, c);
                    var t1 = u?.Info(c)?.Type ?? "text";
                    var t2 = v?.Info(c)?.Type ?? "text";
                    if (before == after && t1 == t2 && c < m && c < n) continue;
                    yield return new Change
                    {
                        Sheet = sheet,
                        Cell = Address(r, c),
                        Before = before,
                        After = after,
                        Type = c >= m ? "+" : c >= n ? "−" : t1 != t2 ? t1 + " → " + t2 : "→"
                    };
                }
            }
        }
    }
}

public sealed class Session
{
    private readonly List<(Book book, string label)> revisions = new();
    int position;
    public Session(Book book) => revisions.Add((book, T("ui.original")));
    public Book Original => revisions[0].book;
    public Book Current => revisions[position].book;
    public bool CanUndo => position > 0;
    public bool CanRedo => position < revisions.Count - 1;
    public Book Target(int direction) => revisions[direction == 0 ? 0 : position + Math.Sign(direction)].book;
    public IEnumerable<string> Journal => revisions.Take(position + 1).Select(e => e.label);
    public void Commit(Book book, string label)
    {
        revisions.RemoveRange(position + 1, revisions.Count - position - 1);
        revisions.Add((book, label));
        position++;
    }
    public void Undo() { if (CanUndo) position--; }
    public void Redo() { if (CanRedo) position++; }
    public void Reset() => position = 0;
}

public static class Batch
{
    public static readonly string[] Inputs = ".csv .tsv .txt .xlsx .xlsm .ods .json .jsonl .ndjson".Split(' ');
    public static string[] ListFiles(string folder) => Directory.EnumerateFiles(folder)
        .Where(f => Inputs.Contains(Path.GetExtension(f).ToLowerInvariant()) && !Path.GetFileName(f).StartsWith("~$"))
        .OrderBy(f => f, StringComparer.Ordinal).ToArray();

    public static List<string> Run(IEnumerable<string> paths, Recipe recipe, string directory, string format,
        bool stop, CancellationToken token, Action<string> progress = null, string encoding = null, char delimiter = '\0')
    {
        recipe.Validate();
        if (!new[] { "xlsx", "csv", "tsv", "json", "jsonl" }.Contains(format)) throw new ArgumentException(nameof(format));
        Directory.CreateDirectory(directory);
        var result = new List<string>();
        int index = 0;
        foreach (var input in paths)
        {
            token.ThrowIfCancellationRequested();
            var label = (++index).ToString("0000");
            progress?.Invoke(label);
            try
            {
                var source = Files.Open(input, token, false, encoding, delimiter);
                var copy = recipe.Preview(source, token);
                var scan = Doctor.Scan(copy, recipe.Checks, token);
                var root = Path.Combine(directory, label + "-" + Path.GetFileNameWithoutExtension(input));
                bool flat = format != "xlsx";
                for (int i = 0; i < (flat ? copy.Sheets.Count : 1); i++)
                {
                    string suffix = flat && copy.Sheets.Count > 1 ? "-" + (i + 1) : "";
                    Files.Save(copy, root + suffix + "." + format, token, i, rebuild: copy.Signed || copy.Protected || Path.GetExtension(input).ToLowerInvariant() != ".xlsx");
                }
                Report.Export(root + ".report.html", copy, scan, false, recipe.Steps.Where(s => s.Enabled).Select(s => s.Label), source, token);
                result.Add(label + " OK " + scan.Score + "/100");
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                result.Add(label + " ERROR " + ex.GetType().Name);
                if (stop) break;
            }
        }
        Files.WriteNew(Path.Combine(directory, "batch-" + Guid.NewGuid().ToString("N") + ".txt"), s =>
        {
            using var w = new StreamWriter(s, Encoding.UTF8, 4096, true);
            foreach (var message in result) w.WriteLine(message);
        });
        return result;
    }
}
