using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Text;

namespace ExcelMedic;

static class WorkflowTests
{
    static int checks;
    static void Check(bool ok, string description)
    {
        if (!ok) throw new Exception(description);
        checks++;
    }
    public static void Run()
    {
        var dir = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "medic-" + Guid.NewGuid().ToString("N")));
        string P(string file) => Path.Combine(dir.FullName, file);
        var lang = Loc.Language;
        try
        {
            string[] keys = Loc.Keys("en").Keys.OrderBy(x => x).ToArray();
            foreach (var loc in new[] { "ru", "kk", "en" })
            {
                Loc.Language = loc;
                Check(Loc.Keys(loc).Keys.OrderBy(x => x).SequenceEqual(keys), "Locale parity " + loc);
                foreach (var key in keys)
                {
                    var label = Loc.T(key, 1, 2, 3, 4, 5);
                    if (label == key || string.IsNullOrWhiteSpace(label)) throw new Exception(key);
                }
                Check(Recipe.Transforms.All(s => Loc.T("table." + s) != "table." + s), "Labels " + loc);
            }
            var input = P("confidential.csv");
            var content = "ID,City,Tag\r\n00001,  Sample City  , <script>private</script> \r\n00002,  Мектеп  ,NULL\r\n";
            File.WriteAllText(input, content, Encoding.UTF8);
            var book = Files.Open(input); var initial = Doctor.Scan(book);
            long completed = -1, total = -1;
            var multiple = book.Copy();
            multiple.Sheets.Add(book.Sheets[0].Copy());
            Doctor.Scan(multiple, progress: (done, size) =>
            {
                if (done < completed || done > size) throw new Exception("Scan progress out of order");
                completed = done;
                total = size;
            });
            Check(completed == 6 && completed == total, "Progress across sheets");
            multiple.Signed = true;
            Check(!Doctor.Scan(multiple).Issues.Any(i => i.After != null), "Signed document is read-only");
            try { Doctor.Apply(multiple, initial.Issues); throw new Exception("Signed document modified"); }
            catch (InvalidOperationException) { checks++; }
            var session = new Session(book);
            var recipe = new Recipe();
            recipe.Steps.Add(new Step { Action = "safe" });
            recipe.Steps.Add(new Step { Action = "transform", Enabled = false, Parameters = new TableOptions { Operation = "clear", Columns = "2" } });
            recipe.Checks.Weights.Add("warning", 14);
            recipe.Checks.Rules.Add(new Rule { Column = "City", Op = "required" });
            recipe.Save(P("steps.json"));
            recipe = Recipe.Load(P("steps.json"));
            Check(recipe.Checks.Weights["warning"] == 14 && recipe.Checks.Rules.Count == 1, "Load rules");
            var next = recipe.Preview(book);
            Check(next.Sheets[0].Rows[1][1] == "Sample City" && next.Sheets[0].Rows[1][0] == "00001", "Preview");
            Check(book.Sheets[0].Rows[1][1] == "  Sample City  ", "No mutation");
            Check(!Change.Diff(next, recipe.Preview(next)).Any(), "Idempotent");
            Check(Change.Diff(book, next).Count() == 3, "Diff");
            session.Commit(next, "safe");
            Check(session.Target(-1) == book && session.Current == next, "Non-mutating history preview");
            session.Undo(); Check(session.Current == book && session.CanRedo, "Undo");
            session.Redo(); Check(session.Current == next && session.CanUndo, "Redo");
            session.Reset(); session.Commit(next.Copy(), "new"); Check(!session.CanRedo, "Branch");
            foreach (string ext in new[] { "html", "xlsx", "json", "csv" })
            {
                string path = P("private." + ext);
                Report.Export(path, book, initial);
                string output = ext == "html" ? File.ReadAllText(path) : string.Join("\n", Files.Open(path).Sheets[0].Rows.SelectMany(r => r.Values));
                Check(!output.Contains("private") && !output.Contains("Sample City") && !output.Contains("confidential.csv") && !output.Contains("ui."), "Redaction " + ext);
            }
            Report.Export(P("full.html"), next, Doctor.Scan(next), true, session.Journal, book);
            string html = File.ReadAllText(P("full.html"));
            Check(html.Contains("&lt;script&gt;") && !html.Contains("<script>"), "HTML escaping");
            File.WriteAllText(P("bad.json"), "{\"Version\":1,\"Checks\":{\"Rules\":[]},\"Steps\":[{\"Action\":\"exec\"}]}");
            try { Recipe.Load(P("bad.json")); throw new Exception("Untrusted step accepted"); }
            catch (InvalidDataException) { checks++; }
            try { recipe.Preview(book, new CancellationToken(true)); throw new Exception("No cancellation"); }
            catch (OperationCanceledException) { checks++; }
            var logs = Batch.Run(new[] { input, P("missing.csv"), input }, recipe, P("results"), "xlsx", false, default);
            Check(logs.Count == 3 && logs[1].Contains("ERROR") && logs.Last().Contains("OK"), "Batch continue");
            Check(Batch.Run(new[] { P("missing.csv"), input }, recipe, P("stop"), "xlsx", true, default).Count == 1, "Batch stop");
            Check(File.ReadAllText(input) == content, "Original intact");
            var random = new Random(947);
            for (int k = 0; k < 100; k++)
            {
                int col = random.Next(0, 16384);
                int decoded = Change.Letter(col).Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);
                Check(decoded == col + 1, "Address round trip");
                string value = string.Concat(Enumerable.Range(0, random.Next(0, 64)).Select(_ => "авҚa\n ß,\t\"0"[random.Next(11)]));
                File.WriteAllText(P("sample.csv"), Files.Escape(value, ',') + ",OK\r\n", Encoding.UTF8);
                Check(Files.ReadDelimited(P("sample.csv"), delimiter: ',').Single()[0] == value, "CSV round trip");
            }
            Console.WriteLine("Workflow and property checks: " + checks);
        }
        finally { Loc.Language = lang; dir.Delete(true); }
    }
}
