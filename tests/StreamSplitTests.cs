using System;
using System.IO;
using System.Linq;
using System.Threading;

namespace ExcelMedic;

public static class StreamSplitTests
{
    public static void Run()
    {
        int assertions = 0;
        void Check(bool result, string name)
        {
            if (!result) throw new InvalidOperationException(name);
            assertions++;
        }
        void Refuse<T>(Action run) where T : Exception
        {
            try { run(); }
            catch (T) { assertions++; return; }
            throw new InvalidOperationException("Expected " + typeof(T).Name);
        }
        string root = Path.Combine(Path.GetTempPath(), "em-split-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string At(string name) => Path.Combine(root, name);
        try
        {
            var csv = At("orders.csv");
            string text = "ID;=Header\r\n01;\"A\r\nB\"\r\n02;\"a\"\"b\"\r\n03;=1+2\r\n04;Әлі\r\n05;end";
            File.WriteAllText(csv, text);
            var result = Files.SplitDelimited(csv, At("parts"), 2);
            Check(result == (3L, 5L), "Partial last file");
            var files = Directory.GetFiles(At("parts")).OrderBy(f => f, StringComparer.Ordinal).ToArray();
            Check(files.Length == 3 && files[2] == At("parts/part-000003.csv".Replace('/', Path.DirectorySeparatorChar)), "Names");
            var chunks = files.Select(f => Files.ReadDelimited(f).ToArray()).ToArray();
            Check(chunks.All(c => c[0].SequenceEqual(new[] { "ID", "'=Header" })), "Repeated safe header");
            Check(chunks.Select(c => c.Length).SequenceEqual(new[] { 3, 3, 2 }), "Size excludes header");
            Check(chunks.SelectMany(c => c.Skip(1)).Select(r => r[1]).SequenceEqual(
                new[] { "A\r\nB", "a\"b", "'=1+2", "Әлі", "end" }), "Roundtrip order and escaping");
            Refuse<IOException>(() => Files.SplitDelimited(csv, At("parts"), 2));
            Refuse<ArgumentOutOfRangeException>(() => Files.SplitDelimited(csv, At("invalid"), 0));
            Check(File.ReadAllText(csv) == text, "Source unchanged");

            var tsv = At("data.tsv");
            File.WriteAllText(tsv, "Key\tValue\nA\t1\nB\t2\n");
            Check(Files.SplitDelimited(tsv, At("exact"), 1) == (2L, 2L), "Exact multiple");
            Check(File.ReadAllText(Path.Combine(At("exact"), "part-000002.tsv")).Contains("B\t2"), "TSV delimiter");
            File.WriteAllText(tsv, "Header");
            Check(Files.SplitDelimited(tsv, At("head"), 12) == (1L, 0L), "Header only");
            File.WriteAllText(tsv, "");
            Refuse<InvalidDataException>(() => Files.SplitDelimited(tsv, At("empty"), 2));
            using var cancel = new CancellationTokenSource();
            Refuse<OperationCanceledException>(() => Files.SplitDelimited(csv, At("cancel"), 1, cancel.Token,
                (part, count) => cancel.Cancel()));
            Check(Directory.GetFiles(At("cancel")).Length == 1, "Keep verified parts on cancellation");
            File.WriteAllText(csv, "id,value\n1,x\n2,y\n3,a\n4,\"unterminated");
            Refuse<InvalidDataException>(() => Files.SplitDelimited(csv, At("bad"), 2));
            Check(Directory.GetFiles(At("bad")).Length == 1, "Remove temporary file on malformed input");
            Console.WriteLine("Streaming split checks: " + assertions);
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)) File.Delete(file);
            foreach (var folder in Directory.EnumerateDirectories(root)) Directory.Delete(folder);
            Directory.Delete(root);
        }
    }
}
