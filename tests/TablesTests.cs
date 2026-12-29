using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using ExcelMedic;

namespace ExcelMedic;

public static class TablesTests
{
    static int count;
    static void Check(bool condition, string label)
    {
        if (!condition) throw new Exception(label);
        count++;
    }

    static void Refuse<T>(Action action, string label) where T : Exception
    {
        try { action(); }
        catch (T) { count++; return; }
        throw new Exception("Expected rejection: " + label);
    }

    static Book Data(params string[] lines)
    {
        var sh = new Sheet("Data");
        foreach (var line in lines) sh.Rows.Add(new Row(line.Split('|')));
        return new Book { Source = "synthetic.xlsx", Sheets = { sh } };
    }

    static List<Row> Rows(Book book) => book.Sheets[0].Rows;
    static void Apply(Book book, string op, string cols = null, string find = null, string value = null)
    {
        Tables.Transform(book, new TableOptions { Operation = op, Columns = cols, Find = find, Value = value });
    }

    static void Joins()
    {
        var a = Data("ID|Name", "01|Alma", "02|Arman", "|Unknown");
        var b = Data("Name|id", "Alma|01", "B|04", "Blank|");
        Book Merge(string op) => Tables.Merge(new[] { a, b }, new TableOptions { Operation = op });
        Check(Rows(Merge("unionall")).Count == 7, "append");
        Check(Rows(Merge("union"))[4][0] == "04" && Rows(Merge("union")).Count == 6, "union map");
        Check(Rows(Merge("inner")).Count == 2 && Rows(Merge("inner"))[1][3] == "01", "inner");
        Check(Rows(Merge("left")).Count == 4 && Rows(Merge("left"))[3][2] == "", "left");
        Check(Rows(Merge("right")).Count == 4 && Rows(Merge("right"))[2][3] == "04", "right");
        Check(Rows(Merge("full")).Count == 6, "full incl. blanks");
        Check(Rows(Merge("anti")).Count == 3 && Rows(Merge("anti"))[1][0] == "02", "anti");
        var trace = Tables.Merge(new[] { a, b }, new TableOptions { Operation = "inner", SourceColumns = true });
        Check(Rows(trace)[1][4] == "synthetic.xlsx" && Rows(trace)[1][9] == "2", "provenance");
        var duplicates = Data("ID", "01", "01");
        Check(Rows(Tables.Merge(new[] { a, duplicates }, new TableOptions { Operation = "inner" })).Count == 3,
            "one to many");
        Refuse<InvalidOperationException>(() => Tables.Merge(new[] { duplicates, duplicates },
            new TableOptions { Operation = "left" }), "many to many");
        Refuse<InvalidOperationException>(() => Tables.Merge(new[] { Data("ID|id") }, new TableOptions()), "headers");
        a.Sheets.Add(b.Sheets[0]);
        Check(Rows(Tables.Merge(new[] { a }, new TableOptions { AllSheets = true })).Count == 7, "all sheets");
        Check(Rows(a).Count == 4 && Rows(b)[0][0] == "Name", "input preserved");
    }

    static void TypedKeys()
    {
        var source = Data("Value", "1", "1", "1", "1", "1", "1");
        Rows(source)[2].SetInfo(0, new CellInfo { Type = "n" });
        Rows(source)[3].SetInfo(0, new CellInfo { Type = "b" });
        Rows(source)[4].SetInfo(0, new CellInfo { Type = "n", IsDate = true });
        Rows(source)[5].SetInfo(0, new CellInfo { Type = "s" });
        Rows(source)[6].SetInfo(0, new CellInfo { Type = "inlineStr" });
        foreach (string op in new[] { "dedupe", "last", "fullest" })
        {
            foreach (string columns in new[] { null, "1" })
            {
                var copy = source.Copy();
                Apply(copy, op, columns);
                Check(Rows(copy).Count == 5, op + " separates text, numeric, Boolean and date " + columns);
            }
        }
        var union = Tables.Merge(new[] { source, source.Copy() }, new TableOptions { Operation = "union" });
        Check(Rows(union).Count == 5 && Rows(union)[4].Info(0)?.IsDate == true, "UNION type-aware keys");
        var withFormula = Data("Label|Value", "X|1", "X|1", "X|1");
        Rows(withFormula)[1].SetInfo(1, new CellInfo { Formula = "1", Type = "n" });
        Rows(withFormula)[2].SetInfo(1, new CellInfo { Formula = "", Type = "n" });
        Rows(withFormula)[3].SetInfo(1, new CellInfo { Formula = "", Type = "n" });
        var literal = Data("Value|Label", "=1|X", "1|X", "1|X");
        var result = Tables.Merge(new[] { withFormula, literal }, new TableOptions { Operation = "union" });
        Check(Rows(result).Count == 6 && Rows(result)[1][1] == "=1" && Rows(result)[4][1] == "=1",
            "UNION distinguishes original formulas and literal text after reordering");
    }

    static void Calendars()
    {
        var a = Data("ID|Date", "A|41830");
        Rows(a)[1].SetInfo(1, new CellInfo { Type = "n", IsDate = true });
        var b = a.Copy();
        b.Date1904 = true;
        foreach (string op in new[] { "inner", "full", "union", "unionall" })
            Refuse<InvalidOperationException>(() => Tables.Merge(new[] { a, b }, new TableOptions { Operation = op }),
                "mixed date systems " + op);
        Refuse<InvalidOperationException>(() => Tables.Compare(a, b, new TableOptions { Columns = "1" }),
            "same serial must not compare equal across date systems");
        foreach (string op in new[] { "union", "inner" })
            Check(Tables.Merge(new[] { b, b.Copy() }, new TableOptions { Operation = op }).Date1904, op + " preserves epoch");
        Rows(a)[1][1] = Rows(b)[1][1] = "2026-01-31";
        Check(Rows(Tables.Merge(new[] { a, b }, new TableOptions { Operation = "union" })).Count == 2,
            "no serial, independent of epoch");
        Check(Rows(Tables.Compare(a, b, new TableOptions()))[1][0] == Loc.T("table.same"), "text dates across epochs");
        Rows(a)[1][1] = "60";
        Rows(a)[1].SetInfo(1, new CellInfo { Type = "n", IsDate = true });
        Refuse<InvalidOperationException>(() => Tables.Split(a, new TableOptions { Operation = "month", Columns = "2" }),
            "day 60 in 1900 calendar is fictitious");
    }

    static void Compare()
    {
        var a = Data("ID|Name|Price|Removed", "01|One|1.25|X", "02|Two|2|Y", "03|Three|9|Z");
        var b = Data("Added|Name|id|Price", "Z|Two|02|2", "Y| ONE |01|1.26", "U|Four|04|8");
        Rows(a)[2].SetInfo(2, new CellInfo { Type = "n", Formula = "1+1" });
        Rows(b)[1].SetInfo(3, new CellInfo { Type = "n", Formula = "1*2" });
        var opt = new TableOptions { Columns = "1", Tolerance = 0.01m, IgnoreCase = true, IgnoreSpaces = true };
        var rows = Rows(Tables.Compare(a, b, opt));
        int Count(string code) => rows.Count(r => r[0] == Loc.T("table." + code));
        Check(Count("removedColumn") == 1 && Count("addedColumn") == 1 && Count("header") == 1, "column changes");
        Check(Count("added") == 1 && Count("removed") == 1 && Count("same") == 1, "row changes");
        Check(Count("changed") == 1 && rows.Any(r => r[8] == "1+1" && r[9] == "1*2"), "formula changes");
        Check(Count("total") == 1, "column sums");
        var old = Data("ID|Name", "001|1", "001|2");
        Refuse<InvalidOperationException>(() => Tables.Compare(old, old, opt), "ambiguous key");
        Refuse<InvalidOperationException>(() => Tables.Compare(a, Data("Missing"), opt), "missing key");
        var newer = old.Copy();
        Rows(newer)[1].SetInfo(1, new CellInfo { Type = "n" });
        Check(Rows(Tables.Compare(old, newer, new TableOptions()))[1][0] == Loc.T("table.changed"), "cell type");
        Check(Rows(Tables.Compare(Data("A|B", "a|bc", "ab|c"), Data("B|A", "c|ab", "bc|a"),
            new TableOptions { Columns = "1,2" })).Count == 3, "compound keys");
    }

    static void Split()
    {
        var data = Data("Region|Date", "A/B|2026-02-20", "A?B|27.02.2026", "A/B|2026-03", "|2026-04-12");
        var groups = Tables.Split(data, new TableOptions { Operation = "value" });
        Check(groups.Sheets.Count == 3 && groups.Sheets[0].Rows.Count == 3, "value split");
        Check(groups.Sheets[1].Name == "A_B (2)" && groups.Sheets[2].Rows[0][1] == "Date", "sheet naming");
        Check(Tables.Split(data, new TableOptions { Operation = "rows", Size = 3 }).Sheets[1].Rows.Count == 2,
            "chunk split repeats header");
        var opt = new TableOptions { Operation = "month", Columns = "2" };
        Check(Tables.Split(data, opt).Sheets[0].Rows.Count == 3, "month parse");
        Rows(data)[1][1] = "03/04/2026";
        Refuse<InvalidOperationException>(() => Tables.Split(data, opt), "ambiguous date");
        Rows(data)[1][1] = "0";
        Rows(data)[1].Info(1).IsDate = true;
        data.Date1904 = true;
        Check(Tables.Split(data, opt).Sheets[0].Name == "1904-01", "Mac date system");
        Rows(data)[1].SetInfo(0, new CellInfo { Formula = "A2", Type = "n" });
        var parts = Tables.Split(data, new TableOptions());
        Check(Rows(parts)[1][0] == "=A2" && Rows(parts)[1].Info(0) == null, "explicit inert formula");
    }

    static void Text()
    {
        var data = Data("Name|City", " әҒқҢөҰүҺі |г. Астана", "A\u200B\u00A0\u00A0B|Other");
        Apply(data, "trim");
        Apply(data, "upper", "1");
        Check(Rows(data)[1][0] == "ӘҒҚҢӨҰҮҺІ", "Kazakh uppercase");
        Apply(data, "lower", "1");
        Apply(data, "capitalize", "1");
        Check(Rows(data)[1][0] == "Әғқңөұүһі", "Kazakh capitalize");
        Apply(data, "clean");
        Check(Rows(data)[2][0] == "A b", "Unicode clean");
        Apply(data, "dictionary", "2", value: "г. Астана\tАстана\nAlma\tTest");
        Check(Rows(data)[1][1] == "Астана" && Rows(data)[2][1] == "Other", "exact dictionary");
        Refuse<InvalidOperationException>(() => Apply(data, "dictionary", value: "X\tY\nX\tZ"), "dictionary conflicts");
        Apply(data, "replace", "2", "Other", "$1");
        Check(Rows(data)[2][1] == "$1", "literal dollar");
        Apply(data, "regex", "2", @"\$(\d)", "ID_$1");
        Check(Rows(data)[2][1] == "ID_1", "capture");
        Apply(data, "splittext", "1", " ");
        Apply(data, "jointext", "3,4", value: "-");
        Check(Rows(data)[2][4] == "A-b" && Rows(data)[2][0] == "A b", "append text");
        var extract = Data("Amount|Mail|Tel|When", "X -3.9 kg|to a@example.test|# +7 (111) 222-3344|On 2026-10-03");
        Apply(extract, "numbers", "1");
        Apply(extract, "email", "2");
        Apply(extract, "phone", "3");
        Apply(extract, "date", "4");
        Check(Rows(extract)[1].Values.SequenceEqual(new[] { "-3.9", "a@example.test", "+7 (111) 222-3344", "2026-10-03" }),
            "extract patterns");
    }

    static void FillAndRemove()
    {
        var raw = Data("A|B|C", "1|X|", "|X|", "3|Y|", "9||");
        var mean = raw.Copy();
        Apply(mean, "mean", "1");
        Check(Rows(mean)[2][0].StartsWith("4.33", StringComparison.Ordinal), "mean");
        Apply(raw, "median", "1");
        Apply(raw, "mode", "2");
        Apply(raw, "fill", "3", value: "0");
        Check(Rows(raw)[2][0] == "3" && Rows(raw)[4][1] == "X" && Rows(raw)[4][2] == "0", "fill methods");
        Refuse<InvalidOperationException>(() => Apply(raw, "mean", "2"), "non-numeric");
        Refuse<InvalidOperationException>(() => Apply(Data("A", "1", "2", ""), "mode", "1"), "mode tie");
        var spaces = Data("A||B", "1||", "||", "||2", "||");
        Apply(spaces, "emptycols");
        Apply(spaces, "emptyrows");
        Check(Rows(spaces).Count == 3 && Rows(spaces)[2][1] == "2", "empty structure");
        Apply(spaces, "down", "1");
        Apply(spaces, "up", "2");
        Check(Rows(spaces)[1][1] == "2" && Rows(spaces)[2][0] == "1", "directions");
        var source = Data("A|B", "X|", "X|2", "X|", "|3", "|4");
        foreach (string op in new[] { "dedupe", "last", "fullest" })
        {
            var copy = source.Copy();
            Apply(copy, op, "1");
            Check(Rows(copy).Count == 4 && Rows(copy)[1][1] == (op == "fullest" ? "2" : ""), op);
        }
        Apply(source, "dedupe");
        Check(Rows(source).Count == 5, "all columns");
    }

    static void Safety()
    {
        var raw = Data("Name|Address", "Alma|a@example.test", "Test|x@example.test");
        var copy = raw.Copy();
        copy.Sheets.Add(raw.Sheets[0].Copy());
        Tables.Transform(copy, new TableOptions { AllSheets = true, Operation = "alias", Columns = "1" });
        Check(Rows(copy)[1][0] == "ID_0001" && copy.Sheets[1].Rows[1][0] == "ID_0001" && copy.Rebuild, "aliases");
        Apply(copy, "mask", "2");
        Check(Rows(copy)[1][1] == "***@example.test", "mask");
        Apply(copy, "clear", "2");
        Check(Rows(copy)[2][1] == "", "clear");
        Rows(raw)[2].SetInfo(0, new CellInfo { Formula = "A1", Type = "str" });
        Refuse<InvalidOperationException>(() => Apply(raw, "mask", "1"), "mask formula");
        Check(Rows(raw)[1][0] == "Alma", "atomic failure");
        Apply(raw, "upper", "1");
        Check(Rows(raw)[2][0] == "Test" && Rows(raw)[2].Info(0).Formula == "A1", "formula preserved");
        Refuse<OperationCanceledException>(() => Tables.Transform(raw,
            new TableOptions { Operation = "upper" }, new CancellationToken(true)), "cancel");
        raw.Protected = true;
        Refuse<InvalidOperationException>(() => Apply(raw, "upper"), "protected");
        raw.Protected = false;
        raw.Signed = true;
        Refuse<InvalidOperationException>(() => Apply(raw, "upper"), "signed");
    }

    static void RoundTrip()
    {
        string file = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            var source = Data("A|B", "001|K", "002|L");
            Rows(source)[1].SetInfo(1, new CellInfo { Formula = "SUM(A1:A5)" });
            var data = Tables.Split(source, new TableOptions { Operation = "rows", Size = 1 });
            Files.Save(data, file);
            var read = Files.Open(file);
            Check(read.Sheets.Count == 2 && Rows(read)[1][0] == "001" && Rows(read)[1][1] == "=SUM(A1:A5)"
                && Rows(read)[1].Info(1)?.Formula == null, "XLSX round trip");
        }
        finally { if (File.Exists(file)) File.Delete(file); }
    }

    public static void Run()
    {
        count = 0;
        Joins();
        TypedKeys();
        Calendars();
        Compare();
        Split();
        Text();
        FillAndRemove();
        Safety();
        RoundTrip();
        Console.WriteLine("Tables: " + count + " checks");
    }
}
