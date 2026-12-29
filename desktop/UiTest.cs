using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace ExcelMedic;

public partial class MainWindow
{
    // Integration smoke test. Render only our own window with synthetic examples, never the desktop.
    async void UiTest()
    {
        try
        {
            var folder = Path.GetFullPath(arguments[1]);
            Directory.CreateDirectory(folder);
            async Task Shot(string name)
            {
                await Dispatcher.InvokeAsync(() => UpdateLayout(), DispatcherPriority.ApplicationIdle);
                var content = (FrameworkElement)Content;
                var image = new RenderTargetBitmap((int)content.ActualWidth, (int)content.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                image.Render((Visual)Content);
                var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(image));
                using var s = new FileStream(Path.Combine(folder, name + ".png"), FileMode.CreateNew); png.Save(s);
            }
            Width = 1320; Height = 860;
            LanguageCode("ru"); theme = "light"; ApplyTheme(); Render(); await Shot("home");
            if (!File.Exists(Example)) throw new FileNotFoundException("Missing demo workbook");
            // The worker can finish before the dispatcher assigns Session and scan.
            // Await the full UI operation instead of polling the activity indicator.
            await OpenAsync(Example);
            if (scan == null || scan.Issues.Count == 0) throw new InvalidOperationException("No demo findings");
            await Shot("diagnostics");
            Jump(scan.Issues.First());
            if (table.Items.Count == 0) throw new InvalidOperationException("No rows");
            await Shot("data");
            LanguageCode("kk"); theme = "dark"; ApplyTheme(); Show("scan"); await Shot("dark-kk");
            LanguageCode("en"); Width = 1000; Height = 690; theme = "light"; ApplyTheme(); Show("clean"); await Shot("clean-en");
            Width = 1240; Height = 800; zoom = 1.25; ApplyTheme(); Show("scan"); await Shot("zoom-en");
            // Exercise the actual preview dialog and its commit path in a nested modal dispatcher.
            async Task Review(bool accept)
            {
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
                timer.Tick += (_, _) =>
                {
                    var d = Application.Current.Windows.OfType<Form>().FirstOrDefault();
                    if (d == null) return;
                    timer.Stop();
                    d.DialogResult = accept && d.Title.EndsWith(U("preview"), StringComparison.Ordinal);
                };
                timer.Start();
                try { await FixAsync(true); }
                finally { timer.Stop(); }
            }
            await Review(false);
            if (session.CanUndo || scan.Issues.Count != 20) throw new InvalidOperationException("Cancel mutated the book.");
            await Review(true);
            if (!session.CanUndo || scan.Issues.Count != 17) throw new InvalidOperationException("Preview not applied.");
            var b = Current;
            session.Undo(); if (session.Current != session.Original) throw new InvalidOperationException();
            session.Redo(); if (session.Current != b) throw new InvalidOperationException();
            Files.Save(b, Path.Combine(folder, "verified.xlsx"));
            Application.Current.Shutdown(0);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.ToString());
            Application.Current.Shutdown(1);
        }
    }
}
