using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;
using static ExcelMedic.Loc;
using Path = System.IO.Path;

namespace ExcelMedic;

public partial class MainWindow
{
    void Page(UIElement content) => Body.Children.Add(new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = content });
    static Button Tile(string glyph, string key, string note, Action action)
    {
        var b = Btn(U(key), action);
        b.Padding = new Thickness(17, 17, 13, 18); b.Margin = Gap(0, 11, 10);
        var p = new DockPanel();
        var ico = Space(Icon(glyph, "Accent", 22), bottom: 13);
        DockPanel.SetDock(ico, Dock.Top);
        p.Children.Add(ico);
        p.Children.Add(V(Text(U(key), 16, "Ink", true, true), Space(Text(U(note), 13, "Subtle", wrap: true), 6)));
        b.Content = p; b.HorizontalContentAlignment = HorizontalAlignment.Stretch;
        return b;
    }
    static UniformGrid Tiles(int n, params UIElement[] tiles) => AddAll(new UniformGrid { Columns = n }, tiles);
    void Home()
    {
        var drop = V(Space(Icon("\uE898", "Accent", 36), bottom: 16), Text(U("drop"), 22, "Ink", true, true),
            Space(Text("XLSX   ·   CSV   ·   TSV   ·   XLSM   ·   JSON   ·   ODS", 13, "Subtle"), 7, 20),
            Flow(Btn(U("open"), () => Pick(), true, "\uE8E5"), Btn(U("folder"), () => BatchDialog(), false, "\uED25")),
            Space(Text(U("originalSafe"), 12, "Subtle"), 13));
        foreach (FrameworkElement item in drop.Children) item.HorizontalAlignment = HorizontalAlignment.Center;
        var zone = new Grid { Margin = Gap(0, 21, 10) };
        var rect = new Rectangle { RadiusX = 13, RadiusY = 13, Stroke = Paint("#68BBA7"), StrokeDashArray = new DoubleCollection { 6, 4 }, StrokeThickness = 1.5, Fill = Paint("Mint") };
        AddAll(zone, rect, Space(drop, 26, 23));
        zone.DragEnter += (_, _) => rect.StrokeThickness = 3;
        zone.DragLeave += (_, _) => rect.StrokeThickness = 1.5;
        var pane = V(Space(Text(U("tagline"), 26, "Ink", true, true), 0, 16), zone,
            Space(Text(U("quick"), 17, "Ink", true), bottom: 12),
            Tiles(3, Tile("\uE82D", "demo", "demoNote", Demo), Tile("\uE8B1", "tables", "toolsNote", () => Show("tables")),
                Tile("\uE90F", "recipes", "recipeNote", Recipes)));
        if (Current != null) pane.Children.Add(Btn(U("resume", scan.Score, scan.Issues.Count), () => Show("scan"), true));
        if (recent.Count > 0)
        {
            pane.Children.Add(Space(Text(U("recent"), 16, "Ink", true), 11, 9));
            foreach (string path in recent)
            {
                var b = Btn(Path.GetFileName(path), () => Open(path), false, "\uE8A5");
                b.HorizontalContentAlignment = HorizontalAlignment.Left; b.ToolTip = path; pane.Children.Add(b);
            }
        }
        AddAll(pane, Flow(Btn(U("encoding"), ImportOptions), Btn(U("recovery"), () => Pick(true))));
        Page(pane);
    }
    string Example => Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "examples", "demo-dirty-data.xlsx");
    void Demo()
    {
        if (File.Exists(Example)) { Open(Example); return; }
        string path = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\..\examples\demo-dirty-data.xlsx"));
        if (File.Exists(path)) Open(path); else MessageBox.Show(this, U("demoMissing"));
    }
    static string[] Categories => "text number date duplicate missing formula rule anomaly header".Split(' ');
    static readonly string[] levels = "critical error warning suspect tip info".Split(' ');
    static readonly string[] colors = "#AF2743 #E05E54 #E7A535 #8667D4 #2492BB #4BBAA3".Split(' ');
    UIElement Gauge()
    {
        const double r = 36;
        var ring = new Grid { Width = 88, Height = 88 };
        int score = scan.Score;
        Brush stroke = Paint(score < 60 ? "#D95D51" : score < 85 ? "#D9942C" : "#0FA487");
        var circle = new Ellipse { Stroke = Paint("Line"), StrokeThickness = 7, Margin = new Thickness(4.5) };
        var number = Text(score.ToString(), 26, "Ink", true); number.HorizontalAlignment = HorizontalAlignment.Center;
        AddAll(ring, circle, number);
        double angle = (Math.Min(99.9999, score) * 3.6 - 90) * Math.PI / 180;
        var shape = new PathFigure { StartPoint = new Point(44, 8) };
        shape.Segments.Add(new ArcSegment(new Point(44 + r * Math.Cos(angle), 44 + r * Math.Sin(angle)), new Size(r, r), 0, score > 50, SweepDirection.Clockwise, true));
        if (score > 0) ring.Children.Add(new System.Windows.Shapes.Path { Data = new PathGeometry(new[] { shape }), Stroke = stroke, StrokeThickness = 7, StrokeStartLineCap = PenLineCap.Round, StrokeEndLineCap = PenLineCap.Round });
        return ring;
    }
    sealed class Finding
    {
        public Issue Item { get; set; }
        public string Level => U(Item.Severity);
        public string Location { get; set; }
        public string Sheet { get; set; }
        public string Explanation => Item.Description;
        public string Before => Item.Before;
        public string After => Item.After ?? "—";
    }
    void Dashboard()
    {
        var root = new DockPanel();
        Body.Children.Add(root);
        var head = new Grid();
        head.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.05, GridUnitType.Star) });
        head.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1.3, GridUnitType.Star) });
        var grade = new DockPanel();
        var ring = Space((FrameworkElement)Gauge(), right: 16);
        DockPanel.SetDock(ring, Dock.Left);
        int fixes = Recipe.Fixes(scan, false).Count();
        var more = Btn(U("passport") + "  ›", Passport); more.Padding = new Thickness(10, 5, 10, 5); more.HorizontalAlignment = HorizontalAlignment.Left;
        AddAll(grade, ring, V(Text(U("score"), 16, "Ink", true), Space(Text(U("fixable", fixes), 13, "Subtle"), 5, 10), more));
        var totals = levels.Select(l => scan.Issues.Count(i => i.Severity == l)).ToArray();
        var stripe = new Grid { Height = 8, Margin = Gap(12, 11) };
        if (scan.Issues.Count == 0) stripe.Background = Paint("Line");
        for (int i = 0; i < levels.Length; i++)
        {
            stripe.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(totals[i], GridUnitType.Star) });
            var bar = new Border { Background = Paint(colors[i]), ToolTip = U(levels[i]) + " · " + totals[i], CornerRadius = new CornerRadius(2) };
            Grid.SetColumn(bar, i); stripe.Children.Add(bar);
        }
        var counts = Flow();
        for (int i = 0; i < totals.Length; i++)
            if (totals[i] != 0) counts.Children.Add(Space(H(new Ellipse { Width = 8, Height = 8, Fill = Paint(colors[i]) }, Space(Text(U(levels[i]) + "  " + totals[i].ToString("N0"), 12, "Subtle"), left: 6)), right: 14, bottom: 3));
        var distribution = Card(V(Text(U("issues") + " · " + scan.Issues.Count.ToString("N0"), 16, "Ink", true), stripe, counts));
        Grid.SetColumn(distribution, 1); AddAll(head, Space(Card(grade), right: 12), distribution);
        var top = V(head);
        DockPanel.SetDock(top, Dock.Top); root.Children.Add(top);
        var data = GridView();
        Column(data, U("level"), "Level", 130); Column(data, U("sheet"), "Sheet", 115); Column(data, U("cell"), "Location", 78);
        Column(data, U("explain"), "Explanation", 1, true); Column(data, U("before"), "Before", 123); Column(data, U("after"), "After", 112);
        var filter = Select(new[] { U("all") }.Concat(Categories.Select(c => U(c))), Array.IndexOf(Categories, category) + 1);
        var severity = Select(new[] { U("levels") }.Concat(levels.Select(k => U(k))));
        var search = Input(); search.Width = 175; search.ToolTip = U("search");
        var detail = Text("", 13, "Subtle", wrap: true); detail.MaxHeight = 62;
        var details = new DockPanel();
        var go = Btn(U("goto"), () => { if (data.SelectedItem is Finding item) Jump(item.Item); });
        DockPanel.SetDock(go, Dock.Right); AddAll(details, go, detail);
        void FilterRows()
        {
            category = filter.SelectedIndex <= 0 ? "" : Categories[filter.SelectedIndex - 1];
            var term = search.Text.Trim();
            data.ItemsSource = scan.Issues.Where(i => (category == "" || i.Category == category) &&
                (severity.SelectedIndex <= 0 || i.Severity == levels[severity.SelectedIndex - 1]) &&
                (term.Length == 0 || new[] { i.Before, i.Description, i.Id, Change.Address(i.Row, i.Column), Current.Sheets[i.Sheet].Name }
                    .Any(v => v?.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0)))
                .Select(i => new Finding { Item = i, Location = Change.Address(i.Row, i.Column), Sheet = Current.Sheets[i.Sheet].Name }).ToList();
            data.SelectedIndex = data.Items.Count == 0 ? -1 : 0;
            go.IsEnabled = data.Items.Count > 0;
            if (data.Items.Count == 0) detail.Text = U("none");
        }
        var delay = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(220) };
        delay.Tick += (_, _) => { delay.Stop(); if (data.IsLoaded) FilterRows(); };
        search.TextChanged += (_, _) => { delay.Stop(); delay.Start(); };
        filter.SelectionChanged += (_, _) => FilterRows();
        severity.SelectionChanged += (_, _) => FilterRows();
        data.SelectionChanged += (_, _) =>
        {
            if (data.SelectedItem is Finding f)
            {
                var i = f.Item;
                detail.Text = i.Id + "   ·   " + i.Risk + "\n" + i.Advice;
                detail.ToolTip = i.Description + "\n" + detail.Text;
            }
        };
        data.MouseDoubleClick += (_, _) => { if (data.SelectedItem is Finding f) Jump(f.Item); };
        var controls = Flow(Space(filter, right: 9), Space(severity, right: 13), Space(Text(U("search"), 13, "Subtle"), right: 7), search);
        var bottom = Flow(Btn(U("fixAll"), () => Fix(false), true, "\uE73E"), Btn(U("safe"), () => Fix(true)),
            Btn(U("selection"), () => Fix(false, data.SelectedItems.Cast<Finding>().Select(f => f.Item).ToArray())), Btn(U("expert"), () => Show("clean")), Btn(U("reports"), Reports));
        AddAll(top, Space(controls, 15, 12));
        var foot = V(Space(details, 12, 7), bottom); DockPanel.SetDock(foot, Dock.Bottom);
        AddAll(root, foot, Card(data, 1)); FilterRows();
    }
    void Jump(Issue item)
    {
        sheetIndex = item.Sheet; view = "data"; Render();
        if (table != null && item.Row >= 0 && item.Row < table.Items.Count && item.Column >= 0 && item.Column + 1 < table.Columns.Count)
        {
            table.SelectedIndex = item.Row;
            var cell = new DataGridCellInfo(table.SelectedItem, table.Columns[item.Column + 1]);
            table.CurrentCell = cell; table.ScrollIntoView(cell.Item, cell.Column); table.Focus();
        }
    }
    DataGrid table;
    sealed class Record
    {
        public int Number { get; set; }
        public Row Data { get; set; }
        public string this[int i] => Change.Display(Data, i);
    }
    void DataView()
    {
        var root = new DockPanel();
        Body.Children.Add(root);
        var choose = Select(Current.Sheets.Select(s => s.Name), sheetIndex);
        choose.MaxWidth = 215;
        var sheet = Current.Sheets[sheetIndex];
        var grid = table = GridView();
        grid.SelectionUnit = DataGridSelectionUnit.CellOrRowHeader;
        Column(grid, "#", "Number", 68);
        int width = sheet.Width;
        for (int c = 0; c < width; c++) Column(grid, Change.Letter(c), "[" + c + "]", 140);
        grid.FrozenColumnCount = Math.Min(2, grid.Columns.Count);
        grid.ItemsSource = sheet.Rows.Select((r, i) => new Record { Number = i + 1, Data = r }).ToList();
        var formula = Text(U("selectCell"), 13, "Subtle");
        grid.CurrentCellChanged += (_, _) =>
        {
            if (!(grid.CurrentCell.Item is Record row)) return;
            int col = grid.Columns.IndexOf(grid.CurrentColumn) - 1;
            if (col < 0) return;
            formula.Text = Change.Address(row.Number - 1, col) + "   ·   " + row[col] + (row.Data.Info(col)?.Formula == null ? "" : "     →     " + row.Data[col]);
            formula.ToolTip = formula.Text;
        };
        var top = V(Flow(Space(choose, right: 10), Btn(U("edit"), EditCell), Btn(U("passport"), Passport), Btn(U("scan"), () => Show("scan"))), Space(formula, 8, 12));
        DockPanel.SetDock(top, Dock.Top); AddAll(root, top, Card(grid, 1));
        choose.SelectionChanged += (_, _) => { sheetIndex = choose.SelectedIndex; Render(); };
    }
    void Passport()
    {
        var d = new Form(this, U("passport"), 650);
        var info = new FileInfo(session.Original.Source);
        d.Note(info.Name + "   ·   " + (info.Exists ? info.Length.ToString("N0") + " B" : "—") + "   ·   " +
            (Current.EncodingName ?? Path.GetExtension(info.Name).TrimStart('.').ToUpperInvariant()) + "  " + Current.Delimiter.ToString().Trim('\0'));
        d.Note(U("objects", Current.Styles, Current.Images, Current.BlankStyled));
        foreach (var s in Current.Sheets)
            d.Note($"{s.Name}  ·  {s.Rows.Count:N0} × {s.Width:N0}    {s.State}    " + U("hidden", s.Rows.Count(r => r.Hidden), s.HiddenColumns.Count));
        foreach (var n in Current.Notes) d.Note(n);
        d.Note(U("method")); d.Note(U("limits"));
        d.Buttons.Children.Add(Btn(U("close"), () => d.Close())); d.ShowDialog();
    }
}
