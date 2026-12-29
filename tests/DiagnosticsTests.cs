using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace ExcelMedic;

public static class DiagnosticsTests
{
    static int count;
    static void Check(bool ok, string name)
    {
        count++;
        if (!ok) throw new Exception("diagnostics: " + name);
    }

    static Book Data(params Row[] rows)
    {
        var book = new Book();
        book.Sheets.Add(new Sheet("Data"));
        book.Sheets[0].Rows.AddRange(rows);
        return book;
    }

    static Issue Find(Diagnosis d, string code, int row = -1, int col = -1)
        => d.Issues.FirstOrDefault(i => i.Code == code && (row == -1 || i.Row == row) && (col == -1 || i.Column == col));

    static void Core()
    {
        Check(Doctor.Scan(new Book()).Score == 0, "empty book has no positive score");
        Check(Find(Doctor.Scan(Data()), "EmptySheet") != null, "empty sheet");
        Check(Doctor.Scan(Data(new Row("Header"))).Filled == 1, "one cell");
        Check(Find(Doctor.Scan(Data(new Row("  abc ")), new Options { Headers = false }), "Spaces")?.Safe == true, "headerless");
        var duplicateHeaders = Doctor.Scan(Data(new Row("A", "a", "")));
        Check(Find(duplicateHeaders, "HeaderDuplicate", 0, 1) != null && Find(duplicateHeaders, "HeaderMissing", 0, 2) != null, "headers");

        var b = Data(new Row("Name"), new Row("  ӘҒҚҢӨҰҮҺІ "));
        var d = Doctor.Scan(b);
        Check(d.Score == 92 && d.Filled == 2 && d.Inspected == 2, "weighted score");
        Check(Doctor.Scan(b, new Options { Weights = { ["tip"] = 80 } }).Score == 60, "custom score");
        Check(Doctor.Scan(b, new Options { Disabled = new[] { "text" } }).Score == 100, "category filter");
        var copy = b.Copy();
        Doctor.Apply(copy, d.Issues);
        Check(copy.Sheets[0].Rows[1][0] == "ӘҒҚҢӨҰҮҺІ" && b.Sheets[0].Rows[1][0].Length == 12, "copy retains spelling");
        bool stale = false;
        try { Doctor.Apply(copy, d.Issues); } catch (InvalidOperationException) { stale = true; }
        Check(stale, "stale preview");
        b.Sheets[0].Rows[1].Hidden = true;
        Check(Find(Doctor.Scan(b), "Spaces").After == null, "hidden row");
        b.Sheets[0].Rows[1].Hidden = false;
        b.Sheets[0].HiddenColumns.Add(0);
        Check(Find(Doctor.Scan(b), "Spaces").After == null, "hidden column");
        b.Sheets[0].HiddenColumns.Clear();
        b.Sheets[0].State = "veryHidden";
        Check(Find(Doctor.Scan(b), "Spaces").After == null, "hidden sheet");
        b.Sheets[0].State = "visible";
        b.Protected = true;
        Check(Find(Doctor.Scan(b), "Spaces").After == null, "protected book");
        Check(Doctor.Clean("\t  Привет\u00A0   мир\u200B \r\n A\u030A ") == "Привет мир\nÅ", "Unicode cleanup");
        Check(Find(Doctor.Scan(Data(new Row("x"), new Row("Cлово"))), "Scripts") != null, "mixed scripts");
        Check(Find(Doctor.Scan(Data(new Row("x"), new Row("Алматы English"))), "Scripts") == null, "separate words");

        var rng = new Random(8912);
        var alphabet = "Әңге ІН ҚҰ ABC⛄ \n\t\u200B\uFEFF\u00A0";
        for (int k = 0; k < 150; k++)
        {
            var sample = new string(Enumerable.Range(0, rng.Next(80)).Select(i => alphabet[rng.Next(alphabet.Length)]).ToArray());
            Check(Doctor.Clean(Doctor.Clean(sample)) == Doctor.Clean(sample), "clean idempotence");
        }
        var cancel = new CancellationToken(true);
        bool stopped = false;
        try { Doctor.Scan(b, token: cancel); } catch (OperationCanceledException) { stopped = true; }
        Check(stopped, "cancellation");
    }

    static void DatesNumbers()
    {
        Check(!Doctor.TrySerial(60, false, out _), "fictitious leap day");
        Check(Doctor.TrySerial(59, false, out var d59) && d59 == new DateTime(1900, 2, 28), "day 59");
        Check(Doctor.TrySerial(61.5m, false, out var d61) && d61 == new DateTime(1900, 3, 1, 12, 0, 0), "day 61.5");
        Check(Doctor.TrySerial(0, true, out var mac) && mac == new DateTime(1904, 1, 1), "1904 epoch");
        var serial = new Row("60");
        serial.SetInfo(0, new CellInfo { Type = "n", IsDate = true });
        var xl = Data(new Row("date"), serial);
        Check(Find(Doctor.Scan(xl), "ExcelDate") != null, "1900 invalid day");
        xl.Date1904 = true;
        Check(Find(Doctor.Scan(xl), "ExcelDate") == null, "1904 valid day");
        var book = Data(new Row("date"), new Row("03/04/2026"), new Row("29.02.2025"), new Row("29.02.2024"),
            new Row("2024/02/29 09:30"), new Row("12/31/2026"), new Row("2026-07-28"), new Row("9 March 2025"));
        var scan = Doctor.Scan(book);
        Check(Find(scan, "AmbiguousDate", 1)?.After == null && Find(scan, "AmbiguousDate", 1) != null, "ambiguous date");
        Check(Find(scan, "InvalidDate", 2) != null && Find(scan, "InvalidDate", 3) == null, "leap year");
        Check(Find(scan, "DateText", 3)?.After == "2024-02-29", "ISO");
        Check(Find(scan, "DateText", 4)?.After == "2024-02-29 09:30:00", "date time");
        Check(Find(scan, "DateText", 5)?.After == "2026-12-31", "unambiguous US");
        Check(Find(scan, "DateText", 6) == null, "already ISO");
        Check(Find(scan, "DateText", 7)?.After == "2025-03-09", "month names");
        Check(Find(Doctor.Scan(book, new Options { DateOrder = "dmy" }), "DateText", 1)?.After == "2026-04-03", "explicit DMY");
        Check(Find(Doctor.Scan(book, new Options { DateOrder = "mdy" }), "DateText", 1)?.After == "2026-03-04", "explicit MDY");
        var n = Data(new Row("Price"), new Row("1 200,50 ₸"), new Row("1,234"), new Row("25%"),
            new Row("(12,3)"), new Row("1E3"), new Row("001234"), new Row("123456789012345678"),
            new Row("10,000.20"), new Row("42"), new Row("0.000000000000000000000000000001"));
        n.Sheets[0].Rows[9].SetInfo(0, new CellInfo { Type = "s", Style = "3" });
        var numbers = Doctor.Scan(n);
        Check(Find(numbers, "NumberText", 1)?.After == "1200.50", "currency");
        Check(Find(numbers, "AmbiguousNumber", 2) != null, "decimal or thousands");
        Check(Find(Doctor.Scan(n, new Options { DecimalSeparator = "," }), "NumberText", 2)?.After == "1.234", "explicit comma");
        Check(Find(Doctor.Scan(n, new Options { DecimalSeparator = "." }), "NumberText", 2)?.After == "1234", "explicit period");
        Check(Find(numbers, "NumberText", 3)?.After == "0.25", "percent");
        Check(Find(numbers, "NumberText", 4)?.After == "-12.3", "accounting negative");
        Check(Find(numbers, "NumberText", 5)?.After == "1000", "exponent");
        Check(Find(numbers, "NumberText", 6) == null, "leading zero");
        Check(Find(numbers, "Precision", 7) != null && Find(numbers, "NumberText", 7) == null, "long digits");
        Check(Find(numbers, "NumberText", 8)?.After == "10000.20", "thousands");
        Check(Find(numbers, "NumberText", 9)?.After == "42", "typed text");
        Check(Find(numbers, "Precision", 10) != null, "underflow rejected");
        Doctor.Apply(n, numbers.Issues);
        var changed = n.Sheets[0].Rows[9].Info(0);
        Check(changed.Changed && changed.Type == "n" && changed.Style == "3", "preserve style");
        var ids = new[] { "ИИН", "БИН", "ID", "Account", "Phone", "Артикул", "Postal code", "Номер договора", "Штрихкод" };
        foreach (var id in ids)
            Check(Find(Doctor.Scan(Data(new Row(id), new Row("123,45"))), "NumberText") == null, "protected " + id);
    }

    static void MissingAndDuplicates()
    {
        var rows = Data(new Row("A", "B", "C", "D"), new Row("0", "", "NULL"), new Row("  ", "N/A"), new Row());
        var d = Doctor.Scan(rows);
        Check(Find(d, "EmptyRow", 3) != null, "empty row");
        Check(Find(d, "EmptyColumn", 0, 3) != null, "empty column");
        Check(Find(d, "EmptyCell", 1, 1) != null && Find(d, "EmptyCell", 1, 0) == null, "zero distinct");
        Check(Find(d, "Whitespace", 2, 0) != null && Find(d, "NullLiteral", 2, 1) != null, "markers");
        var book = Data(new Row("Company", "A"), new Row("ТОО «Альфа»", "1"), new Row("альфа ТОО", "2"),
            new Row("ТОО «Альфа»", "2"), new Row("ТОО «Альфа»", "2"));
        var byRow = Doctor.Scan(book);
        Check(Find(byRow, "Duplicate", 4) != null && Find(byRow, "Duplicate", 3) == null, "whole row");
        var byKey = Doctor.Scan(book, new Options { Keys = new[] { 0 } });
        Check(Find(byKey, "Similar", 2) != null && Find(byKey, "Similar", 2).After == null, "token order");
        Check(Find(byKey, "DuplicateKey", 3) != null, "selected key");
        Check(Find(Doctor.Scan(book, new Options { Keys = new[] { 2 } }), "KeyMissing") != null, "bad key");
        book.Sheets.Add(new Sheet("B") { Rows = { new Row("Company", "A"), new Row("ТОО «Альфа»", "1") } });
        Check(Doctor.Scan(book, new Options { AcrossSheets = true }).Issues.Any(i => i.Code == "Duplicate" && i.Sheet == 1), "across sheets");
        Check(!Doctor.Scan(book).Issues.Any(i => i.Code == "Duplicate" && i.Sheet == 1), "independent sheets");
        var outliers = Data(new Row("Total"), new Row("1"), new Row("2"), new Row("2"), new Row("3"),
            new Row("3"), new Row("4"), new Row("5"), new Row("999"));
        Check(Find(Doctor.Scan(outliers), "Outlier", 8) != null, "IQR");
        Check(Find(Doctor.Scan(outliers, new Options { Anomalies = false }), "Outlier") == null, "IQR disabled");
    }

    static void Formulas()
    {
        Row Formula(string f, string result = "", string type = "n")
        {
            var row = new Row("1", "2", result);
            row.SetInfo(2, new CellInfo { Formula = f, Type = type });
            return row;
        }
        var b = Data(new Row("A", "B", "C"), Formula("A2+B2", "3"), Formula("A3+B3", "3"), new Row("1", "2", "15000"),
            Formula("A5+B5", "3"), Formula("C6+$A$1"), Formula("'Missing sheet'!A1"), Formula("[File.xlsx]Data!A2"),
            Formula("#REF!", "#REF!", "e"), Formula("IF(A2=1,\"\",\"x\")", "", "str"),
            Formula("IF(A2=1,\"#REF!\",\"C11\")", "#REF!", "str"));
        var f = Doctor.Scan(b);
        Check(Find(f, "FormulaGap", 3)?.Description.Contains("A4+B4") == true, "missing formula hint");
        Check(Find(f, "Circular", 5) != null, "possible self");
        Check(Find(f, "MissingSheet", 6) != null && Find(f, "ExternalRef", 7) != null, "sheet references");
        Check(Find(f, "FormulaError", 8) != null && Find(f, "BrokenRef", 8) != null, "error formula");
        Check(Find(f, "FormulaBlank", 9) != null && Find(f, "EmptyCell", 9, 2) == null, "formula blank");
        Check(Find(f, "BrokenRef", 10) == null && Find(f, "Circular", 10) == null, "quoted strings excluded");
        Check(f.Issues.All(i => i.Category != "formula" || i.After == null), "formulas manual");
    }

    static void Rules()
    {
        var b = Data(new Row("ID", "Start", "End", "N"), new Row("X", "2026-01-01", "2026-03-31", "2"),
            new Row("X", "2026-03-31", "2026-04-01", "3"), new Row("Y", "2026-03-01", "2026-03-25", "-1"));
        int Fail(params Rule[] rules) => Doctor.Scan(b, new Options { Rules = rules.ToList() }).Issues.Count(i => i.Code == "RuleFailed");
        Rule R(string op, string value, string column = "N") => new Rule { Op = op, Value = value, Column = column };
        Check(Fail(R("noOverlap", "@End|@ID", "Start")) == 2, "overlap inclusive, grouped");
        Check(Fail(R("gt", "@Start", "End")) == 0, "date columns");
        Check(Fail(R("ge", "0", "#4")) == 1, "numbered column");
        Check(Fail(R("unique", "", "ID")) == 2, "unique");
        Check(Fail(R("regex", "^[XY]$", "ID")) == 0, "regex");
        Check(Fail(R("in", "X|Y", "ID")) == 0 && Fail(R("notin", "X", "ID")) == 2, "lists");
        Check(Fail(R("between", "2|3")) == 1, "between");
        Check(Fail(R("integer", "")) == 0 && Fail(R("sequence", "")) == 1, "integer steps");
        var a = R("eq", "2"); var other = R("eq", "3");
        Check(Fail(a, other) == 4, "AND");
        a.Group = other.Group = "or";
        Check(Fail(a, other) == 1, "OR");
        other.Not = true;
        Check(Fail(a, other) == 1, "NOT");
        Check(Find(Doctor.Scan(b, new Options { Rules = { R("regex", "[") } }), "RuleConfig") != null, "bad regex");
        Check(Find(Doctor.Scan(b, new Options { Rules = { R("ge", "@Missing") } }), "RuleConfig") != null, "missing argument");
        Check(Doctor.ValidIin("000000000010") && Doctor.ValidIin("000000000101") && !Doctor.ValidIin("000000000100"), "IIN both passes");
        Check(Doctor.ValidKzIban("KZ07 0000 0000 0000 0000") && !Doctor.ValidKzIban("KZ080000000000000000"), "IBAN");
        var kz = Data(new Row("ЖСН", "БИН", "IBAN", "Телефон"), new Row("X", "Y", "Z", "A"));
        Check(Doctor.Scan(kz).Issues.Count == 0, "KZ off");
        Check(Doctor.Scan(kz, new Options { Kazakhstan = true }).Issues.Count(i => i.Category == "rule") == 4, "KZ on");
    }

    public static void Run()
    {
        count = 0;
        Core();
        DatesNumbers();
        MissingAndDuplicates();
        Formulas();
        Rules();
        foreach (var lang in new[] { "ru", "kk", "en" })
        {
            var keys = Loc.Keys(lang);
            foreach (var op in Doctor.Operators) Check(keys.ContainsKey("op." + op), lang + "." + op);
            Check(keys.Keys.Count(k => k.StartsWith("advice.")) >= 35, lang + ".advice");
        }
        Console.WriteLine($"Diagnostics assertions: {count}");
    }
}
