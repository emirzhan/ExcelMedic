using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading;
using static ExcelMedic.Loc;

namespace ExcelMedic;

public static class Report
{
    public const string Version = "0.1.0-preview.1";
    public static void Export(string path, Book book, Diagnosis scan, bool values = false,
        IEnumerable<string> steps = null, Book original = null, CancellationToken token = default, string category = null)
    {
        var rows = new Sheet("ExcelMedic");
        void Add(params string[] cells) => rows.Rows.Add(new Row(cells));
        Add(T("ui.group"), T("ui.sheet"), T("ui.cell"), T("ui.level"), T("ui.explain"), T("ui.before"), T("ui.after"), T("ui.advice"), "ID");
        Add("ExcelMedic " + Version, DateTimeOffset.Now.ToString("o"), values ? Path.GetFileName(book.Source) : "—");
        Add(T("ui.score"), scan.Score + "/100", T("ui.rows"), book.Sheets.Sum(s => (long)s.Rows.Count).ToString(),
            T("ui.checked"), scan.Inspected.ToString(), T("ui.issues"), scan.Issues.Count.ToString());
        Add(T("ui.method"));
        Add(T("ui.limits"));
        foreach (var g in scan.Issues.GroupBy(i => i.Severity)) Add(T("ui." + g.Key), g.Count().ToString());
        for (int n = 0; n < book.Sheets.Count; n++)
        {
            var s = book.Sheets[n];
            Add(T("ui.sheet"), values ? s.Name : (n + 1).ToString(), T("ui.rows"), s.Rows.Count.ToString(), T("ui.cols"), s.Width.ToString(),
                T("ui.filled"), s.Rows.Sum(r => (long)r.Values.Count(v => !string.IsNullOrEmpty(v))).ToString());
        }
        if (values) foreach (var note in book.Notes) Add(T("ui.info"), note);
        else Add(T("ui.info"), book.Notes.Count.ToString());
        if (steps != null) foreach (var label in steps) Add(T("ui.history"), label);
        if (original != null && !ReferenceEquals(original, book))
        {
            long changes = 0;
            foreach (var c in Change.Diff(original, book, token))
            {
                if (values) Add(T("ui.changed"), c.Sheet, c.Cell, "", c.Type, c.Before, c.After);
                changes++;
            }
            Add(T("ui.changed"), changes.ToString());
        }
        foreach (var issue in scan.Issues)
        {
            token.ThrowIfCancellationRequested();
            if (!string.IsNullOrEmpty(category) && category != issue.Category) continue;
            Add(T("ui." + issue.Category), values ? book.Sheets[issue.Sheet].Name : (issue.Sheet + 1).ToString(),
                Change.Address(issue.Row, issue.Column), T("ui." + issue.Severity),
                values ? issue.Description : T("dx." + issue.Code), values ? issue.Before : "", values ? issue.After : "", issue.Advice, issue.Id);
        }
        if (Path.GetExtension(path).ToLowerInvariant() != ".html")
        {
            var output = new Book();
            output.Sheets.Add(rows);
            Files.Save(output, path, token);
            return;
        }
        Files.WriteNew(path, stream =>
        {
            using var w = new StreamWriter(stream, new UTF8Encoding(false), 65536, true);
            w.Write("<!doctype html><meta charset=utf-8><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\"><title>ExcelMedic</title>");
            w.Write("<style>body{font:14px system-ui;margin:3%;color:#142e44}h1{color:#0c776a}table{border-collapse:collapse;width:100%}td,th{text-align:left;padding:9px;border:1px solid #dce6eb;white-space:pre-wrap;overflow-wrap:anywhere}tr:nth-child(even){background:#f4f8fa}th{background:#17364c;color:white}@media print{@page{size:landscape}body{font-size:9pt}}</style>");
            w.Write("<h1>ExcelMedic · " + scan.Score + "/100</h1><table>");
            bool first = true;
            foreach (var row in rows.Rows)
            {
                token.ThrowIfCancellationRequested();
                w.Write("<tr>");
                foreach (var field in row.Values) w.Write((first ? "<th>" : "<td>") + WebUtility.HtmlEncode(field) + (first ? "</th>" : "</td>"));
                first = false;
                w.Write("</tr>");
            }
            w.Write("</table>");
        }, tmp => { if (new FileInfo(tmp).Length == 0) throw new InvalidDataException(); }, token);
    }
}
