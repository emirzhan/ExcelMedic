using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace ExcelMedic;

public static class FormatsTests
{
    static int checks;
    static void Check(bool value, string message)
    {
        if (!value) throw new Exception(message);
        checks++;
    }

    static void Refuse(Action action, string message)
    {
        try { action(); }
        catch (Exception e) when (e is IOException || e is InvalidDataException || e is XmlException ||
            e is InvalidOperationException || e is OperationCanceledException || e is EncoderFallbackException)
        { checks++; return; }
        throw new Exception(message);
    }

    static void Put(ZipArchive zip, string name, string text)
    {
        zip.GetEntry(name)?.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(text);
    }

    static string Extract(string path, string member)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry(member).Open());
        return reader.ReadToEnd();
    }

    static Book Sample()
    {
        var book = new Book();
        var sheet = new Sheet("Қазақша");
        sheet.Rows.Add(new Row("Name", "Код", "Теңге"));
        sheet.Rows.Add(new Row("  Ә Ғ ", "0012003", " -1,20"));
        sheet.Rows.Add(new Row("a\r\nb\nc", "\t\"\"|;😀", "_x000D_", "a\u0001b"));
        book.Sheets.Add(sheet);
        book.Sheets.Add(new Sheet("Empty"));
        return book;
    }

    public static void Run()
    {
        string dir = Path.Combine(Path.GetTempPath(), "excelmedic-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        string PathFor(string name) => Path.Combine(dir, name);
        try
        {
            checks = 0;
            var book = Sample();
            var path = PathFor("test.xlsx");
            Files.Save(book, path);
            var loaded = Files.Open(path);
            Check(loaded.Sheets[0].Rows[2][2] == "_x000D_" && loaded.Sheets[0].Rows[2][3] == "a\u0001b", "OOXML escapes");
            Check(loaded.Sheets[0].Rows[2][0] == "a\r\nb\nc" && loaded.Sheets[1].Rows.Count == 0, "Line ending or empty worksheet");
            Refuse(() => Files.Save(loaded, path), "Overwrite original");
            var touched = PathFor("touched.xlsx");
            File.Copy(path, touched);
            var stale = Files.Open(touched);
            File.AppendAllText(touched, "changed");
            Refuse(() => Files.Save(stale, PathFor("stale.xlsx")), "Stale patch");
            Check(!File.Exists(PathFor("stale.xlsx")), "Failed export leaked");
            Refuse(() => Files.Open(path, new CancellationToken(true)), "Cancellation");
            Refuse(() => Files.WriteNew(PathFor("verify.txt"), s => s.WriteByte(5),
                _ => throw new IOException("verification failed")), "Bad verification");
            Check(!File.Exists(PathFor("verify.txt")), "Atomic save failed");
            var clash = PathFor("race.txt");
            Refuse(() => Files.WriteNew(clash, s => s.WriteByte(5), _ => File.WriteAllText(clash, "other")), "Race overwrite");
            Check(File.ReadAllText(clash) == "other", "Competing writer lost data");

            string worksheet = "xl/worksheets/sheet1.xml";
            const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            string xml = "<worksheet xmlns=\"" + ns + "\"><cols><col min=\"2\" max=\"3\" hidden=\"1\"/></cols><sheetData>" +
                "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" s=\"1\"><v>45000</v></c></row>" +
                "<row r=\"3\" hidden=\"1\"><c r=\"A3\" s=\"0\"><v>2</v></c><c r=\"C3\" t=\"e\"><f>A3/0</f><v>#DIV/0!</v></c></row>" +
                "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"D3:E3\"/></mergeCells></worksheet>";
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                Put(zip, "xl/styles.xml", "<styleSheet xmlns=\"" + ns + "\"><cellXfs><xf numFmtId=\"0\"/><xf numFmtId=\"14\"/></cellXfs></styleSheet>");
                Put(zip, "xl/sharedStrings.xml", "<sst xmlns=\"" + ns + "\"><si><r><t>Ab</t></r><r><t>Cd</t></r></si></sst>");
                Put(zip, worksheet, xml);
                Put(zip, "xl/other.txt", "keep");
            }
            byte[] original = File.ReadAllBytes(path);
            var complex = Files.Open(path);
            var sheet = complex.Sheets[0];
            Check(sheet.Rows[0][0] == "AbCd" && sheet.Rows[0].Info(1).IsDate, "Shared strings or dates");
            Check(sheet.Rows[2].Hidden && sheet.HiddenColumns.Contains(1) && sheet.Rows[1].Values.Length == 0, "Hidden or sparse");
            Check(sheet.Rows[2].Info(2).Formula == "A3/0" && sheet.Rows[2][2] == "#DIV/0!", "Formula and cache");
            sheet.Rows[0][0] = " =1+1";
            sheet.Rows[1][1] = "FILL";
            sheet.Rows[2][0] = "42";
            sheet.Rows[2].Info(0).Type = "n";
            sheet.Rows[2][1] = "new";
            var output = PathFor("patched.xlsx");
            Files.Save(complex, output);
            var result = Files.Open(output).Sheets[0];
            Check(original.SequenceEqual(File.ReadAllBytes(path)), "Original modified");
            Check(result.Rows[0][0] == " =1+1" && result.Rows[0].Info(0).Formula == null, "Active injection");
            Check(result.Rows[1][1] == "FILL" && result.Rows[2][1] == "new", "Sparse changes");
            Check(result.Rows[2].Info(2).Formula == "A3/0" && result.Rows[2].Info(0).Type == "n" &&
                result.Rows[2].Info(0).Style == "0", "Changes lost metadata");
            Check(Extract(output, "xl/other.txt") == "keep" && Extract(output, worksheet).Contains("D3:E3"), "Lost other parts");
            Check(Files.Optimize(output, PathFor("opt.xlsx")) > 0, "Optimize");
            var rebuilt = PathFor("data.xlsx");
            Files.Save(complex, rebuilt, rebuild: true);
            var flat = Files.Open(rebuilt).Sheets[0];
            Check(flat.Rows[2].Info(2).Formula == null && flat.Rows[2][2] == "=A3/0", "Unsafe flat formula");
            var locked = PathFor("locked.xlsx");
            File.Copy(path, locked);
            using (var z = ZipFile.Open(locked, ZipArchiveMode.Update))
                Put(z, worksheet, xml.Replace("</worksheet>", "<sheetProtection sheet=\"1\"/></worksheet>"));
            Check(Files.Open(locked).Protected, "Protection flag");
            Refuse(() => Files.Save(Files.Open(locked), PathFor("unlock.xlsx")), "Protection bypass");
            var broken = PathFor("broken.xlsx");
            File.Copy(path, broken);
            using (var z = ZipFile.Open(broken, ZipArchiveMode.Update))
                Put(z, worksheet, xml.Substring(0, xml.IndexOf("<row r=\"3\"", StringComparison.Ordinal)) + "<row>");
            Refuse(() => Files.Open(broken), "Silent truncation");
            var salvaged = Files.Open(broken, recover: true);
            Check(salvaged.Recovered && salvaged.Sheets[0].Rows[0][0] == "AbCd", "Partial recovery");
            var truncated = PathFor("truncated.xlsx");
            File.WriteAllBytes(truncated, original.Take(original.Length - 22).ToArray());
            Check(Files.Open(truncated, recover: true).Recovered, "Incomplete ZIP recovery");
            var attack = PathFor("unsafe.xlsx");
            File.Copy(path, attack);
            using (var z = ZipFile.Open(attack, ZipArchiveMode.Update))
                Put(z, worksheet, "<!DOCTYPE worksheet [<!ENTITY x SYSTEM 'file:///nonexistent'>]>" + xml);
            Refuse(() => Files.Open(attack), "DTD accepted");
            using (var z = ZipFile.Open(attack, ZipArchiveMode.Update))
            {
                Put(z, worksheet, xml);
                Put(z, "../bad.xml", "x");
            }
            Refuse(() => Files.Open(attack, recover: true), "Zip Slip");
            using (var z = ZipFile.Open(attack, ZipArchiveMode.Update))
            {
                z.GetEntry("../bad.xml").Delete();
                Put(z, "bomb.txt", new string('a', 5 * 1024 * 1024));
            }
            Refuse(() => Files.Open(attack), "Expansion ratio");
            var csv = PathFor("data.csv");
            File.WriteAllText(csv, "A;B;C\r\n\"hi\"\"there\";\"x\ny\";00123\r\n\r\nend;;", new UTF8Encoding(false));
            var text = Files.Open(csv);
            Check(text.Delimiter == ';' && text.Sheets[0].Rows.Count == 4 && text.Sheets[0].Rows[1][0] == "hi\"there"
                && text.Sheets[0].Rows[1][1] == "x\ny" && text.Sheets[0].Rows[3].Values.Length == 3, "CSV grammar");
            foreach (var enc in new[] { "UTF-8", "UTF-8 BOM", "UTF-16", "UTF-16BE", "windows-1251" })
            {
                text.Sheets[0].Rows[1][0] = "Проверка";
                var dst = PathFor(enc + ".tsv");
                Files.Save(text, dst, encoding: enc);
                Check(Files.Open(dst).Sheets[0].Rows[1][0] == "Проверка", "Encoding " + enc);
            }
            Refuse(() => Files.Save(book, PathFor("loss.csv"), encoding: "windows-1251"), "Lossy encoding");
            Check(Files.Escape("  =1", ',') == "'  =1" && Files.Escape("-1.5", ',') == "-1.5" &&
                Files.Escape("\u200b@abc", ',').StartsWith("'", StringComparison.Ordinal), "CSV formula injection");
            File.WriteAllText(csv, "\"not closed");
            Refuse(() => Files.Open(csv), "Invalid quotes");
            var rng = new Random(54);
            const string chars = "ab;;,,||\t\"\"\r\nӘІé";
            for (int i = 0; i < 128; i++)
            {
                string value = new string(Enumerable.Range(0, rng.Next(50)).Select(_ => chars[rng.Next(chars.Length)]).ToArray());
                File.WriteAllText(csv, Files.Escape(value, ',') + ",x");
                Check(Files.ReadDelimited(csv, delimiter: ',').Single()[0] == value, "Quoted roundtrip");
            }
            foreach (var suffix in new[] { ".json", ".jsonl", ".ndjson" })
            {
                string file = PathFor("demo" + suffix);
                Files.Save(book, file);
                Check(Files.Open(file).Sheets[0].Rows[2][1] == "\t\"\"|;😀", "JSON escaping");
            }
            var json = PathFor("records.json");
            File.WriteAllText(json, "[{\"a\":\"0001\",\"b\":null},{\"c\":24,\"a\":true}]");
            var records = Files.Open(json).Sheets[0];
            Check(records.Rows[0][2] == "c" && records.Rows[1][0] == "0001" && records.Rows[2][2] == "24", "JSON records");
            File.WriteAllText(json, "[{\"a\":1,\"a\":2}]");
            Refuse(() => Files.Open(json), "Duplicate JSON keys");
            var ods = PathFor("data.ods");
            using (var z = ZipFile.Open(ods, ZipArchiveMode.Create))
            using (var w = new StreamWriter(z.CreateEntry("content.xml").Open()))
                w.Write("<table:table xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" " +
                    "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" table:name=\"T\">" +
                    "<table:table-row table:number-rows-repeated=\"2\"><table:table-cell><text:p>test</text:p>" +
                    "</table:table-cell></table:table-row></table:table>");
            Check(Files.Open(ods).Sheets[0].Rows[1][0] == "test", "ODS");
            Check(!Directory.EnumerateFiles(dir, ".em-*").Any(), "Temp files leaked");
            Console.WriteLine("Formats checks: " + checks);
        }
        finally
        {
            foreach (string file in Directory.EnumerateFiles(dir)) File.Delete(file);
            Directory.Delete(dir);
        }
    }
}
