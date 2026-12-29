using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Media;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public partial class MainWindow
{
    static string U(string key, params object[] args) => T("ui." + key, args);
    static Brush Paint(string color) => color[0] == '#' ? (Brush)new BrushConverter().ConvertFrom(color) : (Brush)Application.Current.FindResource(color);
    static Thickness Gap(double top = 0, double bottom = 0, double right = 0, double left = 0) => new(left, top, right, bottom);
    static TextBlock Text(string text, double size = 14, string color = "Ink", bool strong = false, bool wrap = false) =>
        new()
        {
            Text = text,
            FontSize = size,
            Foreground = Paint(color),
            FontWeight = strong ? FontWeights.SemiBold : FontWeights.Normal,
            TextWrapping = wrap ? TextWrapping.Wrap : TextWrapping.NoWrap,
            TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center
        };
    new static TextBlock Icon(string glyph, string color = "Accent", double size = 17)
    {
        var icon = Text(glyph, size, color);
        icon.FontFamily = new FontFamily("Segoe MDL2 Assets");
        return icon;
    }

    static TPanel AddAll<TPanel>(TPanel panel, params UIElement[] elements) where TPanel : Panel
    {
        foreach (var child in elements) if (child != null) panel.Children.Add(child);
        return panel;
    }
    static StackPanel H(params UIElement[] children) => AddAll(new StackPanel { Orientation = Orientation.Horizontal }, children);
    static StackPanel V(params UIElement[] children) => AddAll(new StackPanel(), children);
    static WrapPanel Flow(params UIElement[] children) => AddAll(new WrapPanel(), children);
    static Border Card(UIElement child, int padding = 18, string bg = "Paper") => new()
    { Background = Paint(bg), BorderBrush = Paint("Line"), BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(12), Padding = new Thickness(padding), Child = child };
    static T Space<T>(T control, double top = 0, double bottom = 0, double right = 0, double left = 0) where T : FrameworkElement
    { control.Margin = Gap(top, bottom, right, left); return control; }
    static void Fail(Exception ex)
    {
        string msg = ex is UnauthorizedAccessException ? U("denied") : ex is System.IO.InvalidDataException ? U("badInput") + "\n" + ex.Message : ex.Message;
        MessageBox.Show(msg, "ExcelMedic", MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    static Button Btn(string label, Action click, bool primary = false, string glyph = null)
    {
        string ink = primary ? "#FFFFFF" : "Ink";
        var button = new Button
        {
            Content = glyph == null ? (object)label : H(Space(Icon(glyph, ink, 15), right: 9), Text(label, 14, ink, true)),
            Margin = Gap(right: 7, bottom: 3),
            HorizontalContentAlignment = HorizontalAlignment.Center
        };
        if (primary) { button.Background = button.BorderBrush = Paint("Solid"); button.Foreground = Brushes.White; }
        button.Click += (_, _) => { try { click(); } catch (Exception e) { Fail(e); } };
        System.Windows.Automation.AutomationProperties.SetName(button, label);
        return button;
    }
    static ComboBox Select(IEnumerable<string> names, int index = 0)
    {
        var entries = names.ToArray();
        return new ComboBox { ItemsSource = entries, SelectedIndex = entries.Length > 0 ? Math.Max(0, Math.Min(index, entries.Length - 1)) : -1 };
    }
    static TextBox Input(string value = "", bool multiline = false) => new()
    {
        Text = value ?? "",
        AcceptsReturn = multiline,
        AcceptsTab = multiline,
        Height = multiline ? 110 : 34,
        VerticalScrollBarVisibility = multiline ? ScrollBarVisibility.Auto : ScrollBarVisibility.Hidden
    };
    static CheckBox Check(string key, bool selected = false) => new() { Content = U(key), IsChecked = selected };
    static void Column(DataGrid grid, string title, string path, double width, bool star = false)
    {
        var style = new Style(typeof(TextBlock));
        style.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
        style.Setters.Add(new Setter(FrameworkElement.ToolTipProperty, new Binding(path)));
        grid.Columns.Add(new DataGridTextColumn
        {
            Header = title,
            Binding = new Binding(path) { Mode = BindingMode.OneWay },
            ElementStyle = style,
            Width = new DataGridLength(width, star ? DataGridLengthUnitType.Star : DataGridLengthUnitType.Pixel),
            MinWidth = 65
        });
    }
    static DataGrid GridView()
    {
        var grid = new DataGrid { SelectionMode = DataGridSelectionMode.Extended, ClipboardCopyMode = DataGridClipboardCopyMode.IncludeHeader };
        grid.CopyingRowClipboardContent += (_, e) =>
        {
            for (int i = 0; i < e.ClipboardRowContent.Count; i++)
            {
                var cell = e.ClipboardRowContent[i];
                var text = (cell.Content?.ToString() ?? "").Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
                e.ClipboardRowContent[i] = new DataGridClipboardCellContent(cell.Item, cell.Column, Files.SafeField(text));
            }
        };
        var copy = new MenuItem { Header = U("copy"), Command = System.Windows.Input.ApplicationCommands.Copy, CommandTarget = grid };
        grid.ContextMenu = new ContextMenu();
        grid.ContextMenu.Items.Add(copy);
        return grid;
    }

    sealed class Form : Window
    {
        public StackPanel Fields = new();
        public WrapPanel Buttons = new();
        public Form(Window owner, string title, double width = 530)
        {
            Title = "ExcelMedic   /   " + title; Owner = owner; WindowStartupLocation = WindowStartupLocation.CenterOwner;
            Width = Math.Min(width, SystemParameters.WorkArea.Width - 24); MaxHeight = SystemParameters.WorkArea.Height - 38;
            FontSize = 14; FontFamily = owner.FontFamily; Foreground = Paint("Ink"); Background = Paint("Paper");
            SizeToContent = SizeToContent.Height; ShowInTaskbar = false;
            var panel = new DockPanel { Margin = new Thickness(24) };
            var heading = Space(Text(title, 22, "Ink", true, true), bottom: 14);
            DockPanel.SetDock(heading, Dock.Top); panel.Children.Add(heading);
            DockPanel.SetDock(Buttons, Dock.Bottom); Buttons.Margin = Gap(top: 16); panel.Children.Add(Buttons);
            panel.Children.Add(new ScrollViewer
            {
                Content = Fields,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                MaxHeight = MaxHeight - 175
            });
            Content = panel;
        }
        public T Add<T>(T item, string key = null) where T : FrameworkElement
        {
            if (key != null) Fields.Children.Add(Space(Text(U(key), 13, "Subtle", true, true), top: 9, bottom: 5));
            Fields.Children.Add(item);
            return item;
        }
        public void Note(string s) => Add(Space(Text(s, 13, "Subtle", false, true), bottom: 9));
        public bool Ask(string key = "apply")
        {
            AddAll(Buttons, Btn(U(key), () => DialogResult = true, true), Btn(U("cancel"), () => DialogResult = false));
            return ShowDialog() == true;
        }
    }
}

