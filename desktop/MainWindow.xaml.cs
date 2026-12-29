using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;
using static ExcelMedic.Loc;
using Path = System.IO.Path;

namespace ExcelMedic;

public partial class MainWindow : Window
{
    Session session;
    Diagnosis scan;
    Recipe recipe = new();
    Book Current => session?.Current;
    string view = "home", category = "", theme = "system";
    int sheetIndex;
    CancellationTokenSource work;
    bool closing, dirty, remember;
    double zoom = 1;
    readonly List<string> recent = new();
    readonly string prefs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelMedic", "preferences.txt");
    readonly string[] arguments = Environment.GetCommandLineArgs().Skip(1).ToArray();
    bool CaptureMode => arguments.FirstOrDefault() == "--ui-test";
    string inEncoding;
    char inSeparator;

    public MainWindow()
    {
        InitializeComponent();
        Width = Math.Min(Width, SystemParameters.WorkArea.Width);
        Height = Math.Min(Height, SystemParameters.WorkArea.Height);
        if (!CaptureMode) LoadPreferences();
        ApplyTheme();
        CancelWork.Click += (_, _) => work?.Cancel();
        Drop += (_, e) =>
        {
            if (e.Data.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0 && work == null)
            { if (Directory.Exists(files[0])) BatchDialog(files[0]); else Open(files[0]); }
        };
        PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) work?.Cancel();
            if (work != null || Keyboard.Modifiers != ModifierKeys.Control || e.OriginalSource is TextBox) return;
            switch (e.Key)
            {
                case Key.O: Pick(); break;
                case Key.S: if (Current != null) SaveCopy(); break;
                case Key.Z: if (session?.CanUndo == true) Move(-1); break;
                case Key.Y: if (session?.CanRedo == true) Move(1); break;
                default: return;
            }
            e.Handled = true;
        };
        Closing += (_, e) =>
        {
            if (work != null) { e.Cancel = true; closing = true; work.Cancel(); return; }
            if (!CaptureMode && dirty && !Confirm("discard")) e.Cancel = true;
        };
        Loaded += (_, _) =>
        {
            Render();
            if (CaptureMode) UiTest();
            else if (arguments.Length > 0 && File.Exists(arguments[0])) Open(arguments[0]);
        };
    }
    bool Confirm(string key) => MessageBox.Show(this, U(key), "ExcelMedic", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) == MessageBoxResult.Yes;

    void LoadPreferences()
    {
        try
        {
            var lang = CultureInfo.CurrentUICulture.TwoLetterISOLanguageName;
            LanguageCode(new[] { "ru", "en", "kk" }.Contains(lang) ? lang : "ru");
            if (!File.Exists(prefs)) return;
            var data = File.ReadAllLines(prefs);
            if (data.Length < 4) return;
            if (new[] { "ru", "en", "kk" }.Contains(data[0])) LanguageCode(data[0]);
            theme = data[1];
            remember = data[2] == "yes";
            if (double.TryParse(data[3], NumberStyles.Float, CultureInfo.InvariantCulture, out var z) && z >= .85 && z <= 1.35) zoom = z;
            if (remember) recent.AddRange(data.Skip(4).Where(x => !x.StartsWith(@"\\")).Take(6));
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
    static void LanguageCode(string code) => Loc.Language = code;
    void Preferences()
    {
        if (CaptureMode) return;
        Directory.CreateDirectory(Path.GetDirectoryName(prefs));
        File.WriteAllLines(prefs, new[] { Loc.Language, theme, remember ? "yes" : "no", zoom.ToString(CultureInfo.InvariantCulture) }.Concat(remember ? recent : Array.Empty<string>()));
    }
    void ApplyTheme()
    {
        bool dark = theme == "dark" || (theme == "system" && Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1) is int n && n == 0);
        var keys = "Paper Canvas Line Ink Subtle Mint Accent".Split(' ');
        var palette = (dark ? "1C3141 132432 345163 E6F1FA ACC3D1 21504C 67DFC5" : "FFFFFF F4F7FA DFE6EC 152E40 52697B E0F6EE 087866").Split(' ');
        for (int i = 0; i < keys.Length; i++) Application.Current.Resources[keys[i]] = Paint("#" + palette[i]);
        Shell.LayoutTransform = new ScaleTransform(zoom, zoom);
        MinWidth = Math.Min(940 * zoom, SystemParameters.WorkArea.Width);
    }
    void Settings()
    {
        var d = new Form(this, U("settings"));
        string[] languages = { "ru", "kk", "en" }, themes = { "system", "light", "dark" };
        var l = d.Add(Select(new[] { "Русский", "Қазақша", "English" }, Array.IndexOf(languages, Loc.Language)), "language");
        var t = d.Add(Select(themes.Select(k => U(k)), Array.IndexOf(themes, theme)), "theme");
        double[] scales = { .85, 1, 1.1, 1.25, 1.35 };
        var z = d.Add(Select(scales.Select(v => v.ToString("P0")), Array.IndexOf(scales, zoom)), "zoom");
        var history = d.Add(Check("remember", remember));
        d.Note(U("privacy"));
        d.Note("ExcelMedic " + Report.Version + "  ·  Apache-2.0\nCtrl+O  ·  Ctrl+S  ·  Ctrl+Z  ·  Ctrl+Y  ·  Esc");
        if (!d.Ask()) return;
        LanguageCode(languages[l.SelectedIndex]); theme = themes[t.SelectedIndex]; zoom = scales[z.SelectedIndex];
        remember = history.IsChecked == true;
        if (!remember) recent.Clear();
        Preferences(); ApplyTheme(); Render();
    }
    long rowsRead, rowsTotal;
    void ScanProgress(long done, long total)
    {
        Interlocked.Exchange(ref rowsTotal, total);
        Interlocked.Exchange(ref rowsRead, done);
    }
    async Task<bool> Run(string label, Action<CancellationToken> action)
    {
        if (work != null) return false;
        work = new CancellationTokenSource();
        var watch = Stopwatch.StartNew();
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
        Elapsed.Text = ""; TaskLabel.Text = label; CancelWork.Content = U("cancel");
        Busy.Visibility = Visibility.Visible; Shell.IsEnabled = false;
        ScanProgress(0, 0);
        Meter.IsIndeterminate = true;
        timer.Tick += (_, _) =>
        {
            long total = Interlocked.Read(ref rowsTotal), done = Interlocked.Read(ref rowsRead);
            Elapsed.Text = watch.Elapsed.ToString(@"hh\:mm\:ss");
            if (total <= 0) return;
            Meter.IsIndeterminate = done >= total;
            Meter.Value = Math.Min(100, 100d * done / total);
            Elapsed.Text += $"    ·    {done:N0} / {total:N0} {U("rows")}";
        };
        timer.Start();
        try { await Task.Run(() => action(work.Token)); return !closing; }
        catch (OperationCanceledException) { Status.Text = U("cancelled"); }
        catch (Exception e) { if (CaptureMode) throw; Fail(e); }
        finally
        {
            timer.Stop(); work.Dispose(); work = null; Busy.Visibility = Visibility.Collapsed; Shell.IsEnabled = true;
            if (closing) { closing = false; _ = Dispatcher.BeginInvoke(new Action(Close)); }
        }
        return false;
    }
    string Filter => U("supported") + "|" + string.Join(";", Batch.Inputs.Select(s => "*" + s));
    string Choose(string filter = null)
    {
        var file = new OpenFileDialog { Filter = filter ?? Filter, CheckFileExists = true };
        return file.ShowDialog(this) == true ? file.FileName : null;
    }
    string Destination(string name, string filter)
    {
        var file = new SaveFileDialog { Filter = filter, FileName = name, AddExtension = true, OverwritePrompt = false };
        if (file.ShowDialog(this) != true) return null;
        if (File.Exists(file.FileName)) { MessageBox.Show(this, U("exists")); return null; }
        return file.FileName;
    }
    string Folder()
    {
        using var folder = new System.Windows.Forms.FolderBrowserDialog { ShowNewFolderButton = true };
        return folder.ShowDialog() == System.Windows.Forms.DialogResult.OK ? folder.SelectedPath : null;
    }
    void Pick(bool recovery = false)
    {
        var path = Choose(recovery ? "Excel|*.xlsx;*.xlsm" : null);
        if (path != null) Open(path, recovery);
    }
    async void Open(string path, bool recovery = false) => await OpenAsync(path, recovery);
    async Task OpenAsync(string path, bool recovery = false)
    {
        if (dirty && !Confirm("discard")) return;
        Book next = null; Diagnosis result = null;
        if (!await Run(U(recovery ? "recovery" : "scanning"), t =>
        {
            next = Files.Open(path, t, recovery, inEncoding, inSeparator);
            if (next.Sheets.Count == 0) throw new InvalidDataException(U("noSheet"));
            result = Doctor.Scan(next, recipe.Checks, t, ScanProgress);
        })) return;
        session = new Session(next); scan = result; sheetIndex = 0; category = ""; dirty = false; view = "scan";
        if (!CaptureMode)
        {
            recent.Remove(path); recent.Insert(0, path);
            if (recent.Count > 6) recent.RemoveAt(6);
            if (remember) try { Preferences(); } catch (Exception ex) { Fail(ex); }
        }
        Render();
        if (recovery) Passport();
    }

    void NavItem(Panel panel, string name, string glyph, Action action, bool active = false)
    {
        var b = Btn(U(name), action);
        b.HorizontalContentAlignment = HorizontalAlignment.Left; b.Padding = new Thickness(12, 8, 5, 8);
        b.Margin = Gap(bottom: 2);
        b.Content = H(Space(Icon(glyph, active ? "#65EAC4" : "#A9CBD8", 16), right: 12), Text(U(name), 13, active ? "#FFFFFF" : "#D3E2EB", active));
        b.Background = active ? Paint("#205068") : Brushes.Transparent; b.BorderBrush = Brushes.Transparent;
        panel.Children.Add(b);
    }
    void Section(string key) => Nav.Children.Add(Space(Text(U(key).ToUpperInvariant(), 10.5, "#88AABF", true), 12, 6, left: 11));
    void Render()
    {
        foreach (Panel panel in new Panel[] { Brand, Foot, Nav, TitleBox, Actions, Body }) panel.Children.Clear();
        var logo = new System.Windows.Shapes.Path
        {
            Data = Geometry.Parse("M1,16 L8,16 12,7 18,23 22,16 29,16"),
            Stroke = Brushes.White,
            StrokeThickness = 2.6,
            StrokeLineJoin = PenLineJoin.Round,
            StrokeStartLineCap = PenLineCap.Round,
            StrokeEndLineCap = PenLineCap.Round
        };
        AddAll(Brand, H(new Border { Background = Paint("#0E9D83"), Width = 34, Height = 34, Child = logo, Padding = new Thickness(2), CornerRadius = new CornerRadius(10) },
            Space(Text("ExcelMedic", 20, "#FFFFFF", true), left: 10)));
        NavItem(Nav, "home", "\uE80F", () => Show("home"), view == "home");
        NavItem(Nav, "open", "\uE8E5", () => Pick());
        Section("workspace");
        NavItem(Nav, "scan", "\uE9D9", () => Show("scan"), view == "scan");
        NavItem(Nav, "data", "\uE80A", () => Show("data"), view == "data");
        NavItem(Nav, "clean", "\uE790", () => Show("clean"), view == "clean");
        NavItem(Nav, "rules", "\uE9D5", Rules);
        Section("tools");
        NavItem(Nav, "tables", "\uE8B1", () => Show("tables"), view == "tables");
        NavItem(Nav, "recovery", "\uE72C", () => Pick(true));
        NavItem(Nav, "recipes", "\uE90F", Recipes);
        NavItem(Nav, "reports", "\uE9F9", () => { if (Current == null) Pick(); else Reports(); });
        NavItem(Foot, "settings", "\uE713", Settings);
        AddAll(Foot, Space(H(Icon("\uEA18", "#57D6B9", 14), Space(Text(U("offline"), 12, "#ACC8D6"), left: 8)), top: 6, left: 12));
        TitleBox.Children.Add(Text(U(view), 21, "Ink", true));
        if (Current != null)
        {
            var sub = Text(Path.GetFileName(session.Original.Source) + (dirty ? "  •" : ""), 12, "Subtle");
            sub.ToolTip = session.Original.Source; TitleBox.Children.Add(sub);
            var undo = Btn("↶", () => Move(-1)); undo.ToolTip = U("undo") + "   Ctrl+Z"; undo.IsEnabled = session.CanUndo;
            var redo = Btn("↷", () => Move(1)); redo.ToolTip = U("redo") + "   Ctrl+Y"; redo.IsEnabled = session.CanRedo;
            AddAll(Actions, undo, redo, Btn(U("history"), History), Btn(U("export"), SaveCopy, true, "\uE74E"));
            Status.Text = $"{Current.Sheets.Count} {U("sheets")}     ·     {Current.Sheets.Sum(s => (long)s.Rows.Count):N0} {U("rows")}     ·     {Current.Sheets.Max(s => s.Width):N0} {U("cols")}     ·     {scan.Filled:N0} {U("filled")}     ·     {U("originalSafe")}";
        }
        else
        {
            AddAll(Actions, Btn(U("settings"), Settings, false, "\uE774"));
            Status.Text = "ExcelMedic " + Report.Version + "     ·     " + U("privacy");
        }
        switch (view)
        {
            case "scan": Dashboard(); break;
            case "data": DataView(); break;
            case "clean": Cleaning(); break;
            case "tables": Tools(); break;
            default: Home(); break;
        }
    }
    void Show(string key)
    {
        if (Current == null && key != "home" && key != "tables") { Pick(); return; }
        view = key; category = ""; Render();
    }
}
