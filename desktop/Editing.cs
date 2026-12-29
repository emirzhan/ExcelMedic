using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public partial class MainWindow
{
    static string[] Encodings => new[] { "UTF-8 BOM", "UTF-8", "Windows-1251", "UTF-16", "UTF-16BE" };
    static char[] Separators => new[] { '\0', ',', ';', '\t', '|' };
    static string[] SeparatorNames => new[] { U("auto"), ",", ";", "TAB", "|" };
    void ImportOptions()
    {
        var f = new Form(this, U("encoding"));
        var enc = f.Add(Select(new[] { U("auto") }.Concat(Encodings), Array.IndexOf(Encodings, inEncoding) + 1), "encoding");
        var sep = f.Add(Select(SeparatorNames, Array.IndexOf(Separators, inSeparator)), "delimiter");
        f.Note(U("nextFile"));
        if (!f.Ask()) return;
        inEncoding = enc.SelectedIndex == 0 ? null : Encodings[enc.SelectedIndex - 1]; inSeparator = Separators[sep.SelectedIndex];
    }

    async void SaveCopy()
    {
        var f = new Form(this, U("export"), 610);
        string[] formats = { "xlsx", "csv", "tsv", "json", "jsonl" };
        bool canPatch = !string.IsNullOrEmpty(Current.SourceStamp) && !Current.Rebuild && !Current.Signed && !Current.Recovered && !Current.Protected
            && Path.GetExtension(Current.Source).Equals(".xlsx", StringComparison.OrdinalIgnoreCase);
        var format = f.Add(Select(formats.Select(x => x.ToUpperInvariant())), "format");
        var sheet = f.Add(Select(Current.Sheets.Select(s => s.Name), sheetIndex), "oneSheet");
        var enc = f.Add(Select(Encodings), "encoding");
        var sep = f.Add(Select(SeparatorNames), "delimiter");
        var rebuild = f.Add(Check("dataOnly", !canPatch));
        var note = f.Add(Text("", 13, "Subtle", wrap: true));
        void Update()
        {
            bool flat = format.SelectedIndex != 0;
            sheet.IsEnabled = flat;
            sep.IsEnabled = enc.IsEnabled = format.SelectedIndex == 1 || format.SelectedIndex == 2;
            rebuild.IsEnabled = canPatch && !flat;
            note.Text = flat ? U("flatWarn") : rebuild.IsChecked == true ? U("loss") : U("retain");
        }
        format.SelectionChanged += (_, _) => Update(); rebuild.Click += (_, _) => Update(); Update();
        if (!f.Ask("chooseDest")) return;
        var ext = formats[format.SelectedIndex]; int selected = sheet.SelectedIndex;
        string path = Destination(Path.GetFileNameWithoutExtension(session.Original.Source) + "-medic", ext.ToUpperInvariant() + "|*." + ext);
        if (path == null || !ValidExtension(path, ext)) return;
        bool fresh = rebuild.IsChecked == true;
        string encoding = Encodings[enc.SelectedIndex]; char delimiter = Separators[sep.SelectedIndex];
        if (!await Run(U("saving"), t => Files.Save(Current, path, t, selected, encoding, delimiter, fresh))) return;
        if (ext == "xlsx") dirty = false;
        Render();
        Status.Text = U("saved") + "  " + path;
        if (Confirm("reportNow")) Reports();
    }
    bool ValidExtension(string path, string ext)
    {
        if (Path.GetExtension(path).Equals("." + ext, StringComparison.OrdinalIgnoreCase)) return true;
        MessageBox.Show(this, U("wrongFormat")); return false;
    }
    async void Reports()
    {
        var f = new Form(this, U("reports"));
        string[] formats = { "html", "xlsx", "csv", "json" };
        var format = f.Add(Select(formats.Select(x => x.ToUpperInvariant())), "format");
        var group = f.Add(Select(new[] { U("all") }.Concat(Categories.Select(c => U(c))), Array.IndexOf(Categories, category) + 1), "group");
        var sensitive = f.Add(Check("include"));
        f.Note(U("privateReport"));
        if (!f.Ask("export")) return;
        string ext = formats[format.SelectedIndex], cat = group.SelectedIndex == 0 ? null : Categories[group.SelectedIndex - 1];
        var path = Destination("ExcelMedic-report", ext.ToUpperInvariant() + "|*." + ext);
        if (path == null || !ValidExtension(path, ext)) return;
        bool values = sensitive.IsChecked == true;
        if (await Run(U("saving"), t => Report.Export(path, Current, scan, values, session.Journal, session.Original, t, cat))) Status.Text = U("saved") + "  " + path;
    }
    async void Move(int direction)
    {
        var target = session.Target(direction);
        Diagnosis result = null;
        if (!await Run(U("scanning"), t => result = Doctor.Scan(target, recipe.Checks, t, ScanProgress))) return;
        if (direction == 0) session.Reset(); else if (direction < 0) session.Undo(); else session.Redo();
        sheetIndex = 0; category = ""; view = "scan";
        scan = result; dirty = session.CanUndo; Render();
    }
    void History()
    {
        var d = new Form(this, U("history"));
        int i = 0; foreach (var s in session.Journal) d.Note((++i) + ". " + s);
        d.Buttons.Children.Add(Btn(U("reports"), () => { d.Close(); Reports(); }));
        if (session.CanUndo) d.Buttons.Children.Add(Btn(U("reset"), () => { d.Close(); Move(0); }));
        d.Buttons.Children.Add(Btn(U("close"), () => d.Close())); d.ShowDialog();
    }

    void EditCell()
    {
        if (!(table?.CurrentCell.Item is Record record) || table.CurrentColumn == null) { MessageBox.Show(this, U("selectCell")); return; }
        int col = table.Columns.IndexOf(table.CurrentColumn) - 1;
        if (col < 0 || record.Data.Info(col)?.Formula != null || Current.Protected || Current.Signed) { MessageBox.Show(this, U("locked")); return; }
        var f = new Form(this, U("edit") + " · " + Change.Address(record.Number - 1, col));
        var input = f.Add(Input(record.Data[col], true), "asText");
        if (!f.Ask("preview")) return;
        string value = input.Text;
        Preview(U("edit"), t => { var b = Current.Copy(t); b.Sheets[sheetIndex].Rows[record.Number - 1][col] = value; return b; });
    }
    async void Fix(bool safe, IEnumerable<Issue> items = null) => await FixAsync(safe, items);
    async Task FixAsync(bool safe, IEnumerable<Issue> items = null)
    {
        var changes = (items == null ? Recipe.Fixes(scan, safe) : items.Where(i => i.After != null)).ToList();
        if (changes.Count == 0) { MessageBox.Show(this, U("noFix")); return; }
        await PreviewAsync(U(safe ? "safe" : items != null ? "selection" : "recommended"), t => { var b = Current.Copy(t); Doctor.Apply(b, changes, t); return b; });
    }
    async void Preview(string label, Func<CancellationToken, Book> action, bool tableResult = false) =>
        await PreviewAsync(label, action, tableResult);
    async Task PreviewAsync(string label, Func<CancellationToken, Book> action, bool tableResult = false)
    {
        Book next = null; Diagnosis after = null;
        long count = 0, rows = 0; var sheets = new HashSet<string>();
        var sample = new List<Change>();
        if (!await Run(U("preview"), t =>
        {
            next = action(t);
            if (next.Sheets.Count == 0) throw new InvalidDataException(U("noSheet"));
            after = Doctor.Scan(next, recipe.Checks, t, ScanProgress);
            string last = null;
            foreach (var c in Change.Diff(Current, next, t))
            {
                count++; sheets.Add(c.Sheet);
                string row = c.Sheet + "!" + c.Cell?.TrimStart("ABCDEFGHIJKLMNOPQRSTUVWXYZ".ToCharArray());
                if (last != row) { rows++; last = row; }
                if (sample.Count < 10000) sample.Add(c);
            }
        })) return;
        if (count == 0 && !next.Rebuild) { MessageBox.Show(this, U("noFix")); return; }
        var d = new Form(this, U("preview"), 980);
        d.Add(Text(label, 16, "Accent", true, true));
        d.Note(U("summary", count, rows, sheets.Count, scan.Issues.Count, after.Issues.Count));
        var grid = GridView(); grid.Height = Math.Min(330, SystemParameters.WorkArea.Height * .37);
        Column(grid, U("sheet"), "Sheet", 130); Column(grid, U("cell"), "Cell", 85);
        Column(grid, U("before"), "Before", 1, true); Column(grid, U("after"), "After", 1, true); Column(grid, U("type"), "Type", 125);
        grid.ItemsSource = sample; d.Add(grid);
        if (count > sample.Count) d.Note(U("sample", sample.Count));
        d.Note(U("review"));
        if (next.Rebuild || tableResult) d.Note(U("loss"));
        if (!d.Ask()) return;
        session.Commit(next, label); scan = after; dirty = true; category = ""; sheetIndex = Math.Min(sheetIndex, next.Sheets.Count - 1);
        view = tableResult ? "data" : "scan"; Render();
    }

    void Cleaning()
    {
        var pane = V(Space(Text(U("modes"), 21, "Ink", true), bottom: 12),
            Tiles(3, Tile("\uE73E", "safe", "safeNote", () => Fix(true)), Tile("\uE945", "recommended", "recNote", () => Fix(false)), Tile("\uE713", "expert", "expertNote", () => Transform("trim"))),
            Space(Text(U("tools"), 18, "Ink", true), top: 8, bottom: 12),
            Tiles(3, Tile("\uE8C1", "text", "textNote", () => Transform("clean")), Tile("\uE8C8", "duplicate", "dupNote", () => Transform("dedupe")),
                Tile("\uE8A9", "missing", "missingNote", () => Transform("fill")), Tile("\uE8D7", "numberDate", "numberNote", Rules),
                Tile("\uE72E", "anonym", "anonNote", () => Transform("mask")), Tile("\uE82D", "dict", "dictNote", () => Transform("dictionary"))),
            Space(Text(U("focus"), 17, "Ink", true), top: 9, bottom: 12));
        var links = Flow();
        foreach (string cat in Categories)
            links.Children.Add(Btn(U(cat) + "  " + scan.Issues.Count(i => i.Category == cat), () => { category = cat; view = "scan"; Render(); }));
        pane.Children.Add(links); Page(pane);
    }
    void Tools()
    {
        void Require(Action action) { if (Current != null) action(); else Pick(); }
        var pane = V(Space(Text(U("toolsNote"), 16, "Subtle", wrap: true), bottom: 17),
            Tiles(3, Tile("\uE8B1", "compare", "compareNote", () => Require(() => Combine(true))),
                Tile("\uE710", "merge", "mergeNote", () => Require(() => Combine(false))), Tile("\uE8C4", "split", "splitNote", () => Require(() => Split())),
                Tile("\uE74E", "convert", "convertNote", () => Require(SaveCopy)), Tile("\uE7B8", "folder", "batchNote", () => BatchDialog()),
                Tile("\uE72C", "recovery", "recoverNote", () => Pick(true)), Tile("\uE8B8", "optimize", "optNote", () => Require(Optimize)),
                Tile("\uE946", "passport", "passNote", () => Require(Passport)), Tile("\uE713", "encoding", "nextFile", ImportOptions)));
        pane.Children.Add(Space(Btn(U("streamSplit"), SplitLarge, false, "\uE8C4"), bottom: 12));
        if (Current == null) AddAll(pane, Text(U("firstOpen"), 14, "Subtle", wrap: true), Space(Btn(U("open"), () => Pick(), true), top: 13));
        Page(pane);
    }
    async void SplitLarge()
    {
        var source = Choose("CSV / TSV|*.csv;*.tsv");
        if (source == null) return;
        var dialog = new Form(this, U("streamSplit"));
        dialog.Note(Path.GetFileName(source));
        dialog.Note(U("streamDetails"));
        var size = dialog.Add(Input("100000"), "perFile");
        if (!dialog.Ask("chooseDest")) return;
        if (!long.TryParse(size.Text, out long n) || n <= 0)
        {
            MessageBox.Show(this, T("table.badSize"));
            return;
        }
        var parent = Folder();
        if (parent == null) return;
        string directory = Path.Combine(parent, "ExcelMedic-parts-" + Guid.NewGuid().ToString("N").Substring(0, 10));
        (long Parts, long Rows) result = default;
        if (!await Run(U("streamSplit"), t =>
        {
            long last = 0;
            result = Files.SplitDelimited(source, directory, n, t, (parts, rows) =>
            {
                if (rows - last < 4096) return;
                last = rows;
                Dispatcher.BeginInvoke(new Action(() => TaskLabel.Text = U("streamCount", parts, rows)));
            });
        })) return;
        Status.Text = U("saved") + "  " + directory;
        MessageBox.Show(this, U("streamCount", result.Parts, result.Rows) + "\n" + directory, "ExcelMedic");
    }
    async void Optimize()
    {
        string source = session.Original.Source;
        var path = Destination(Path.GetFileNameWithoutExtension(source) + "-optimized", "XLSX|*.xlsx");
        if (path == null || !ValidExtension(path, "xlsx")) return;
        long before = 0, after = 0;
        if (await Run(U("optimize"), t => { before = new FileInfo(source).Length; after = Files.Optimize(source, path, t); }))
        {
            var line = U("size", before, after, 100.0 - 100.0 * after / Math.Max(1, before));
            MessageBox.Show(this, line, "ExcelMedic");
            if (Confirm("reportNow")) await Run(U("saving"), t => Files.WriteNew(path + ".txt", s => { using var w = new StreamWriter(s); w.WriteLine(line); }, token: t));
        }
    }

    void Combine(bool compare)
    {
        var d = new Form(this, U(compare ? "compare" : "merge"), 600);
        d.Note(U(compare ? "compareNote" : "joinWarn"));
        var source = d.Add(Select(compare ? new[] { U("other") } : new[] { U("other"), U("thisBook"), U("allFolder") }), "source");
        var modes = "unionall union inner left right full anti".Split(' ');
        var operation = compare ? null : d.Add(Select(modes.Select(op => T("table." + op))), "methodLabel");
        var keys = d.Add(Input(), "columns"); d.Note(U("keysNote"));
        var index = d.Add(Select(Current.Sheets.Select(s => s.Name), sheetIndex), "sheet");
        var otherSheet = d.Add(Input("1"), "secondSheet");
        var ignoreCase = d.Add(Check("case")); var ignoreSpace = d.Add(Check("spaces"));
        var trace = compare ? null : d.Add(Check("trace"));
        var tolerance = compare ? d.Add(Input("0"), "tolerance") : null;
        if (!d.Ask("preview")) return;
        var options = new TableOptions
        {
            Operation = compare ? "compare" : modes[operation.SelectedIndex],
            Columns = keys.Text,
            Sheet = index.SelectedIndex,
            OtherSheet = int.Parse(otherSheet.Text) - 1,
            IgnoreCase = ignoreCase.IsChecked == true,
            IgnoreSpaces = ignoreSpace.IsChecked == true,
            SourceColumns = trace?.IsChecked == true,
            AllSheets = source.SelectedIndex == 1,
            Tolerance = compare ? decimal.Parse(tolerance.Text.Replace(',', '.'), CultureInfo.InvariantCulture) : 0
        };
        string[] inputs = Array.Empty<string>();
        if (source.SelectedIndex == 0)
        {
            var ofd = new OpenFileDialog { Filter = Filter, Multiselect = !compare };
            if (ofd.ShowDialog(this) != true) return; inputs = ofd.FileNames;
        }
        if (source.SelectedIndex == 2)
        {
            string folder = Folder(); if (folder == null) return;
            inputs = Batch.ListFiles(folder).Where(p => !string.Equals(p, session.Original.Source, StringComparison.OrdinalIgnoreCase)).ToArray();
        }
        Preview(U(compare ? "compare" : "merge"), t =>
        {
            var books = new[] { Current }.Concat(inputs.Select(p => Files.Open(p, t, false, inEncoding, inSeparator))).ToArray();
            return compare ? Tables.Compare(Current, books[1], options, t) : Tables.Merge(books, options, t);
        }, true);
    }
    void Split(Action<Step> add = null)
    {
        var d = new Form(this, U("split"));
        var modes = new[] { "rows", "value", "month" };
        var mode = d.Add(Select(modes.Select(c => T("table." + c))), "methodLabel");
        var size = d.Add(Input("1000"), "chunk"); var col = d.Add(Input("1"), "column");
        var sheet = d.Add(Input((sheetIndex + 1).ToString()), "sheetNumber");
        if (!d.Ask(add == null ? "preview" : "add")) return;
        var p = new TableOptions { Operation = modes[mode.SelectedIndex], Size = int.Parse(size.Text), Columns = col.Text, Sheet = int.Parse(sheet.Text) - 1 };
        if (add != null) add(new Step { Action = "split", Parameters = p });
        else Preview(U("split"), t => Tables.Split(Current, p, t), true);
    }
    void Transform(string code, Action<Step> add = null)
    {
        var d = new Form(this, U("expert"), 615);
        var modes = Recipe.Transforms;
        var mode = d.Add(Select(modes.Select(op => T("table." + op)), Array.IndexOf(modes, code)), "methodLabel");
        var cols = d.Add(Input(), "columns"); d.Note(U("colsNote"));
        var find = d.Add(Input(), "find");
        var value = d.Add(Input("", true), "value");
        var hint = d.Add(Text("", 13, "Subtle", wrap: true));
        var sheet = d.Add(Input((sheetIndex + 1).ToString()), "sheetNumber");
        var all = d.Add(Check("allSheets")); var headers = d.Add(Check("headers", recipe.Checks.Headers));
        var ic = d.Add(Check("case")); var space = d.Add(Check("spaces"));
        void State()
        {
            string op = modes[mode.SelectedIndex];
            find.IsEnabled = new[] { "regex", "replace", "splittext" }.Contains(op);
            value.IsEnabled = new[] { "replace", "regex", "dictionary", "alias", "jointext", "fill" }.Contains(op);
            hint.Text = U(op == "dictionary" ? "dictionaryHelp" : op == "mask" || op == "alias" || op == "clear" ? "anonNote" : "review");
        }
        mode.SelectionChanged += (_, _) => State(); State();
        if (!d.Ask(add == null ? "preview" : "add")) return;
        var p = new TableOptions
        {
            Operation = modes[mode.SelectedIndex],
            Columns = cols.Text,
            Find = find.Text,
            Value = value.Text,
            Headers = headers.IsChecked == true,
            Sheet = int.Parse(sheet.Text) - 1,
            AllSheets = all.IsChecked == true,
            IgnoreCase = ic.IsChecked == true,
            IgnoreSpaces = space.IsChecked == true
        };
        if (add != null) add(new Step { Action = "transform", Parameters = p });
        else Preview(T("table." + p.Operation), t => { var copy = Current.Copy(t); Tables.Transform(copy, p, t); return copy; });
    }
}
