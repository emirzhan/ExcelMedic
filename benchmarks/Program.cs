using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ExcelMedic;

static class Program
{
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    static long Generate(string path, int count)
    {
        using (var fs = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
        using (var wr = new StreamWriter(fs, new UTF8Encoding(true), 65536))
        {
            wr.WriteLine("ID,Region,Amount,Team");
            for (int i = 0; i < count; i++)
            {
                wr.Write(i.ToString("D10", Inv));
                wr.Write(i % 100 == 0 ? ",  North ," : ",North,");
                wr.Write((100 + i % 1000).ToString(Inv));
                wr.WriteLine(i % 50 == 0 ? "," : ",A");
            }
        }
        return new FileInfo(path).Length;
    }

    static int Main(string[] args)
    {
        CultureInfo.CurrentCulture = Inv;
        if (args.Length != 2 || (args[0] != "stream" && args[0] != "full") ||
            !int.TryParse(args[1], out int n) || n <= 0)
        {
            Console.WriteLine("Benchmarks full|stream ROWS");
            return 2;
        }
        string dir = Path.Combine("out", "bench-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        string input = Path.Combine(dir, "input.csv");
        string output = Path.Combine(dir, "output.csv");
        try
        {
            var bytes = Generate(input, n);
            var process = Process.GetCurrentProcess();
            var cpu = process.TotalProcessorTime;
            var elapsed = Stopwatch.StartNew();
            long scanMs = 0, applyMs = 0, exportMs = 0, outputBytes = 0, readMs;
            int count = 0;
            if (args[0] == "stream")
            {
                foreach (var fields in Files.ReadDelimited(input))
                {
                    if (fields.Length != 4 || (count > 0 && fields[0] != (count - 1).ToString("D10", Inv)))
                        throw new InvalidDataException("Record mismatch");
                    count++;
                }
                if (count != n + 1) throw new InvalidDataException("Row count mismatch");
                readMs = elapsed.ElapsedMilliseconds;
            }
            else
            {
                var book = Files.Open(input);
                if (book.Sheets.Single().Rows.Count != n + 1) throw new InvalidDataException("Row count mismatch");
                readMs = elapsed.ElapsedMilliseconds;
                var d = Doctor.Scan(book);
                if (d.Issues.Count != (n + 49) / 50 + (n + 99) / 100) throw new InvalidDataException("Unexpected findings");
                scanMs = elapsed.ElapsedMilliseconds - readMs;
                Doctor.Apply(book, d.Issues.Where(i => i.Safe));
                if (book.Sheets[0].Rows[1][1] != "North") throw new InvalidDataException("Trim failed");
                applyMs = elapsed.ElapsedMilliseconds - scanMs - readMs;
                Files.Save(book, output);
                exportMs = elapsed.ElapsedMilliseconds - applyMs - scanMs - readMs;
                outputBytes = new FileInfo(output).Length;
            }
            elapsed.Stop();
            var cpuMs = (process.TotalProcessorTime - cpu).TotalMilliseconds;
            process.Refresh();
            var peakMiB = process.PeakWorkingSet64 / 1048576d;
            Console.WriteLine($"| {args[0]} | {n} | {readMs} | {scanMs} | {applyMs} | {exportMs} | " +
                $"{cpuMs:F0} | {100d * cpuMs / elapsed.Elapsed.TotalMilliseconds / Environment.ProcessorCount:F1} | {peakMiB:F1} | " +
                $"{bytes / 1048576d:F1} | {outputBytes / 1048576d:F1} |");
            return 0;
        }
        finally
        {
            File.Delete(input);
            File.Delete(output);
            Directory.Delete(dir);
        }
    }
}
