using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public partial class MainWindow
{
    void Rules()
    {
        var copy = recipe.Copy();
        var o = copy.Checks;
        var f = new Form(this, U("rules"), 705);
        var head = f.Add(Check("headers", o.Headers));
        var kz = f.Add(Check("kazakhstan", o.Kazakhstan));
        var fuzzy = f.Add(Check("fuzzy", o.Fuzzy));
        var across = f.Add(Check("across", o.AcrossSheets));
        var ignoreCase = f.Add(Check("case", o.IgnoreCase));
        var spaces = f.Add(Check("spaces", o.IgnoreSpaces));
        var anomalies = f.Add(Check("iqr", o.Anomalies));
        var keys = f.Add(Input(string.Join(",", (o.Keys ?? Array.Empty<int>()).Select(k => k + 1))), "keyCols");
        var orders = new[] { "auto", "dmy", "mdy" };
        var date = f.Add(Select(new[] { U("auto"), "DD/MM/YYYY", "MM/DD/YYYY" }, Array.IndexOf(orders, o.DateOrder)), "date");
        var separators = new[] { "auto", ".", "," };
        var sep = f.Add(Select(new[] { U("auto"), ".", "," }, Array.IndexOf(separators, o.DecimalSeparator)), "decimal");
        int[] defaults = { 100, 85, 50, 30, 15, 0 };
        var weight = f.Add(Input(string.Join(",", levels.Select((s, i) => o.Weights != null && o.Weights.TryGetValue(s, out int v) ? v : defaults[i]))), "weights");
        f.Note(string.Join(" · ", levels.Select(v => U(v))));
        var list = f.Add(new ListBox { Height = 108, Foreground = Paint("#172D40") }, "ruleList");
        void Refresh()
        {
            list.ItemsSource = o.Rules.Select(x => x.Column + "  " + (x.Not ? "¬ " : "") + T("op." + x.Op) + "  " + x.Value + "   " + x.Group).ToList();
        }
        Refresh();
        f.Add(Flow(Btn(U("add"), () =>
        {
            var dlg = new Form(f, U("rule"));
            var column = dlg.Add(Input(), "ruleColumn");
            var codes = "eq ne gt ge lt le contains lacks starts ends empty required unique regex in notin between integer sequence noOverlap".Split(' ');
            var op = dlg.Add(Select(codes.Select(c => T("op." + c))), "condition");
            var value = dlg.Add(Input(), "ruleValue");
            var group = dlg.Add(Input(), "logic");
            var not = dlg.Add(Check("invert")); dlg.Note(U("ruleHelp"));
            if (!dlg.Ask("add") || string.IsNullOrWhiteSpace(column.Text)) return;
            o.Rules.Add(new Rule { Column = column.Text.Trim(), Op = codes[op.SelectedIndex], Value = value.Text, Group = group.Text, Not = not.IsChecked == true });
            Refresh();
        }), Btn(U("remove"), () => { if (list.SelectedIndex >= 0) o.Rules.RemoveAt(list.SelectedIndex); Refresh(); })));
        f.Note(U("rulesSave"));
        if (!f.Ask()) return;
        try
        {
            var values = weight.Text.Split(',').Select(int.Parse).ToArray();
            if (values.Length != 6 || values.Any(i => i < 0 || i > 100)) throw new FormatException(U("weights"));
            o.Weights = levels.Select((l, i) => new { l, w = values[i] }).ToDictionary(x => x.l, x => x.w);
            o.Keys = string.IsNullOrWhiteSpace(keys.Text) ? null : keys.Text.Split(',').Select(x => int.Parse(x) - 1).ToArray();
            o.Headers = head.IsChecked == true; o.Kazakhstan = kz.IsChecked == true; o.Fuzzy = fuzzy.IsChecked == true;
            o.IgnoreCase = ignoreCase.IsChecked == true; o.IgnoreSpaces = spaces.IsChecked == true; o.AcrossSheets = across.IsChecked == true;
            o.Anomalies = anomalies.IsChecked == true; o.DateOrder = orders[date.SelectedIndex]; o.DecimalSeparator = separators[sep.SelectedIndex];
            copy.Validate(); UpdateRecipe(copy);
        }
        catch (Exception e) { Fail(e); }
    }

    async void UpdateRecipe(Recipe incoming, Action then = null)
    {
        Diagnosis result = null;
        if (Current != null && !await Run(U("scanning"), t => result = Doctor.Scan(Current, incoming.Checks, t))) return;
        scan = result; recipe = incoming; Render(); then?.Invoke();
    }

    void Recipes()
    {
        var f = new Form(this, U("recipes"), 780);
        var draft = recipe.Copy();
        f.Note(U("recipeHelp"));
        var list = f.Add(new ListBox { Height = 192, Foreground = Paint("#172D40") });
        void Refresh(int index = -1)
        {
            list.ItemsSource = draft.Steps.Select((s, i) => (s.Enabled ? "✓  " : "–  ") + (i + 1) + ".  " + s.Label +
                (s.Parameters == null ? "" : "  ·  " + s.Parameters.Columns + "   " + s.Parameters.Find + "   " + s.Parameters.Value)).ToArray();
            list.SelectedIndex = index >= 0 ? index : draft.Steps.Count - 1;
        }
        Refresh();
        void Add(Step s) { draft.Steps.Add(s); Refresh(); }
        void Swap(int delta)
        {
            int i = list.SelectedIndex;
            if (i < 0 || i + delta < 0 || i + delta >= draft.Steps.Count) return;
            var entry = draft.Steps[i]; draft.Steps.RemoveAt(i); draft.Steps.Insert(i + delta, entry); Refresh(i + delta);
        }
        f.Add(Space(Flow(Btn("↑", () => Swap(-1)), Btn("↓", () => Swap(1)), Btn(U("toggle"), () =>
        {
            int i = list.SelectedIndex; if (i < 0) return; draft.Steps[i].Enabled = !draft.Steps[i].Enabled; Refresh(i);
        }), Btn(U("remove"), () => { if (list.SelectedIndex >= 0) draft.Steps.RemoveAt(list.SelectedIndex); Refresh(); }),
        Btn(U("copy"), () => { if (list.SelectedIndex >= 0) Add(draft.Copy().Steps[list.SelectedIndex]); })), top: 10));
        f.Add(Flow(Btn(U("safe"), () => Add(new Step { Action = "safe" })), Btn(U("recommended"), () => Add(new Step { Action = "recommended" })),
            Btn(U("expert"), () => Transform("trim", Add)), Btn(U("split"), () => Split(Add))), "add");
        f.Add(Flow(Btn(U("load"), () =>
        {
            var path = Choose("JSON|*.json"); if (path == null) return;
            draft = Recipe.Load(path); Refresh();
        }), Btn(U("saveRecipe"), () =>
        {
            var path = Destination("ExcelMedic-workflow", "JSON|*.json");
            if (path != null) draft.Save(path);
        }), Btn(U("rules"), () => { f.Close(); UpdateRecipe(draft, Rules); })), "recipeFile");
        f.Note(U("recipeWarning"));
        void RunDraft(bool single)
        {
            if (Current == null) { MessageBox.Show(f, U("firstOpen")); return; }
            if (single && list.SelectedIndex < 0) return;
            var test = draft.Copy();
            if (single) test.Steps = test.Steps.Take(list.SelectedIndex + 1).ToList();
            f.Close();
            UpdateRecipe(draft, () => Preview(string.Join(" → ", test.Steps.Where(s => s.Enabled).Select(s => s.Label)), t => test.Preview(Current, t)));
        }
        if (Current != null) AddAll(f.Buttons, Btn(U("preview"), () => RunDraft(false), true), Btn(U("toStep"), () => RunDraft(true)));
        AddAll(f.Buttons, Btn(U("batch"), () => { f.Close(); UpdateRecipe(draft, () => BatchDialog()); }));
        if (f.Ask("keep")) UpdateRecipe(draft);
    }

    async void BatchDialog(string folder = null)
    {
        try
        {
            folder ??= Folder(); if (folder == null) return;
            var inputs = Batch.ListFiles(folder);
            if (inputs.Length == 0) { MessageBox.Show(this, U("emptyFolder")); return; }
            var f = new Form(this, U("batch"), 650);
            f.Note(folder + "   ·   " + inputs.Length);
            var formats = new[] { "xlsx", "csv", "tsv", "json", "jsonl" };
            var format = f.Add(Select(formats.Select(v => v.ToUpperInvariant())), "format");
            var stop = f.Add(Check("stop", true));
            f.Note(string.Join(" → ", recipe.Steps.Where(s => s.Enabled).Select(s => s.Label)));
            f.Note(U("batchWarning")); f.Note(U("loss"));
            if (!f.Ask("chooseDest")) return;
            var dir = Folder(); if (dir == null) return;
            string dest = Path.Combine(dir, "ExcelMedic-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 6));
            string ext = formats[format.SelectedIndex];
            bool stopOnError = stop.IsChecked == true;
            string log = null;
            if (await Run(U("batch"), t => log = string.Join("\n", Batch.Run(inputs, recipe, dest, ext, stopOnError, t,
                i => Dispatcher.BeginInvoke(new Action(() => TaskLabel.Text = U("batch") + "   " + i + " / " + inputs.Length)), inEncoding, inSeparator))))
            {
                var results = new Form(this, U("batch"));
                results.Note(dest); results.Note(log); results.Buttons.Children.Add(Btn(U("close"), () => results.Close())); results.ShowDialog();
            }
        }
        catch (Exception e) { Fail(e); }
    }
}
