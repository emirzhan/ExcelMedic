using System;
using System.IO;
using System.Text;
using System.Threading;
using System.Linq;
using ExcelMedic;

static class Program
{
    static int Main(string[] args)
    {
        Loc.Language = "en";
        Console.OutputEncoding = Encoding.UTF8;
        using var cancel = new CancellationTokenSource();
        Console.CancelKeyPress += (_, e) => { e.Cancel = true; cancel.Cancel(); };
        var token = cancel.Token;
        try
        {
            if (args.Length < 3)
            {
                Console.WriteLine(@"ExcelMedic CLI 0.1.0-preview.1   Ctrl+C cancels
scan INPUT REPORT.html|.xlsx|.csv|.json [RECIPE.json]
run INPUT OUTPUT RECIPE.json
batch INPUT_DIR NEW_DIR RECIPE.json [xlsx|csv|tsv|json|jsonl]
convert INPUT OUTPUT [SHEET_NUMBER]
recover INPUT.xlsx OUTPUT.xlsx
optimize INPUT.xlsx OUTPUT.xlsx
compare OLD NEW.xlsx REPORT.xlsx [KEYS]
merge FIRST SECOND RESULT.xlsx [unionall|union|inner|left|right|full|anti] [KEYS]
split INPUT OUTPUT.xlsx ROWS_PER_SHEET
stream-split INPUT.csv|INPUT.tsv NEW_DIR DATA_ROWS_PER_FILE
stream INPUT.csv OUTPUT.csv [trim]
Existing destinations are refused. Flat exports select one sheet. Rebuilt workbooks contain data only.
Run and batch apply the supplied operations without interactive preview. Review the recipe first.");
                return args.Length == 0 ? 0 : 2;
            }
            var a = args[1]; var b = args[2];
            string Arg(int n, string fallback = null) => args.Length > n ? args[n] : fallback;
            Book Open(string path) => Files.Open(path, token);
            switch (args[0])
            {
                case "scan":
                    var book = Open(a);
                    var diagnosis = Doctor.Scan(book, Arg(3) == null ? new Options() : Recipe.Load(args[3]).Checks, token);
                    Report.Export(b, book, diagnosis, token: token);
                    Console.WriteLine($"{diagnosis.Score}/100 | {diagnosis.Issues.Count} findings | {diagnosis.Filled} filled");
                    break;
                case "stream-split":
                    if (args.Length != 4 || !long.TryParse(args[3], out long size) || size < 1)
                    {
                        Console.Error.WriteLine("Expected a positive number of data rows per file.");
                        return 2;
                    }
                    var chunks = Files.SplitDelimited(a, b, size, token,
                        (part, rows) => Console.Error.WriteLine($"Part {part} verified | {rows} data rows"));
                    Console.WriteLine($"{chunks.Parts} files | {chunks.Rows} data rows");
                    break;
                case "stream":
                    long count = 0;
                    Files.WriteNew(b, s =>
                    {
                        using var w = new StreamWriter(s, new UTF8Encoding(true, true), 65536, true);
                        char sep = Path.GetExtension(b).ToLowerInvariant() == ".tsv" ? '\t' : ',';
                        bool trim = Arg(3) == "trim";
                        foreach (var fields in Files.ReadDelimited(a, token))
                        {
                            for (int i = 0; i < fields.Length; i++)
                            {
                                if (i > 0) w.Write(sep);
                                w.Write(Files.Escape(trim ? fields[i].Trim() : fields[i], sep));
                            }
                            w.WriteLine();
                            if (++count % 100000 == 0) Console.Error.WriteLine(count);
                        }
                    }, tmp =>
                    {
                        if (Files.ReadDelimited(tmp, token, "utf-8 bom", Path.GetExtension(b).ToLowerInvariant() == ".tsv" ? '\t' : ',').LongCount() != count)
                            throw new InvalidDataException("Row count mismatch");
                    }, token);
                    Console.WriteLine(count);
                    break;
                case "run":
                    var recipe = Recipe.Load(args[3]);
                    var output = recipe.Preview(Open(a), token);
                    Files.Save(output, b, token); break;
                case "batch":
                    var logs = Batch.Run(Batch.ListFiles(a), Recipe.Load(args[3]), b, Arg(4, "xlsx"), false, token, Console.WriteLine);
                    foreach (var line in logs) Console.WriteLine(line);
                    return logs.Any(l => l.Contains(" ERROR ")) ? 1 : 0;
                case "convert":
                    Files.Save(Open(a), b, token, int.Parse(Arg(3, "1")) - 1, rebuild: true); break;
                case "recover":
                    var recovered = Files.Open(a, token, true);
                    Files.Save(recovered, b, token, rebuild: true);
                    Report.Export(b + ".html", recovered, Doctor.Scan(recovered, null, token), true, token: token);
                    break;
                case "optimize": Console.WriteLine(Files.Optimize(a, b, token)); break;
                case "compare":
                    Files.Save(Tables.Compare(Open(a), Open(b), new TableOptions { Columns = Arg(4, "") }, token), args[3], token);
                    break;
                case "merge":
                    Files.Save(Tables.Merge(new[] { Open(a), Open(b) }, new TableOptions { Operation = Arg(4, "unionall"), Columns = Arg(5, "") }, token), args[3], token);
                    break;
                case "split":
                    var split = Tables.Split(Open(a), new TableOptions { Operation = "rows", Size = int.Parse(args[3]) }, token);
                    if (Path.GetExtension(b).ToLowerInvariant() != ".xlsx") throw new ArgumentException("Select .xlsx");
                    Files.Save(split, b, token); break;
                default: throw new ArgumentException("Unknown command");
            }
            return 0;
        }
        catch (OperationCanceledException) { return 130; }
        catch (Exception e) { Console.Error.WriteLine(e.GetType().Name + ": " + e.Message); return 1; }
    }
}
