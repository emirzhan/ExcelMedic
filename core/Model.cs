using System;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace ExcelMedic;

public sealed class CellInfo
{
    public string Type, Formula, Style;
    public bool IsDate, Changed;
    public CellInfo Copy() => (CellInfo)MemberwiseClone();
}

public sealed class Row
{
    public string[] Values;
    public bool Hidden;
    private Dictionary<int, CellInfo> info;
    public Row(params string[] values) => Values = values ?? Array.Empty<string>();
    public CellInfo Info(int col) => info != null && info.TryGetValue(col, out var ci) ? ci : null;
    public void SetInfo(int col, CellInfo metadata)
    {
        if (metadata == null) info?.Remove(col);
        else (info ??= new Dictionary<int, CellInfo>())[col] = metadata;
    }

    public string this[int col]
    {
        get => col < 0 || col >= Values.Length ? "" : Values[col] ?? "";
        set
        {
            if (col < 0) throw new ArgumentOutOfRangeException(nameof(col));
            if (col >= Values.Length) Array.Resize(ref Values, col + 1);
            Values[col] = value;
            SetInfo(col, new CellInfo { Type = "inlineStr", Changed = true, Style = Info(col)?.Style });
        }
    }

    public Row Copy()
    {
        var copy = new Row((string[])Values.Clone()) { Hidden = Hidden };
        if (info != null)
            foreach (var p in info) copy.SetInfo(p.Key, p.Value.Copy());
        return copy;
    }
}

public sealed class Sheet
{
    public string Name, Part, State;
    public int OriginalRows;
    public List<Row> Rows = new();
    public HashSet<int> HiddenColumns = new();
    public Sheet(string name) => Name = name;
    public int Width => Rows.Count == 0 ? 0 : Rows.Max(r => r.Values.Length);
    public Sheet Copy(CancellationToken token = default)
    {
        var copy = (Sheet)MemberwiseClone();
        copy.Rows = Rows.ConvertAll(r =>
        {
            token.ThrowIfCancellationRequested();
            return r.Copy();
        });
        copy.HiddenColumns = new HashSet<int>(HiddenColumns);
        return copy;
    }
}

public sealed class Book
{
    public string Source, SourceStamp, EncodingName;
    public bool Date1904, Recovered, Protected, Signed, Rebuild;
    public int Styles, Images, BlankStyled;
    public char Delimiter;
    public List<Sheet> Sheets = new();
    public List<string> Notes = new();

    public Book Copy(CancellationToken token = default)
    {
        var copy = (Book)MemberwiseClone();
        copy.Sheets = Sheets.ConvertAll(s => s.Copy(token));
        copy.Notes = new List<string>(Notes);
        return copy;
    }
}

public static class Loc
{
    private static readonly Dictionary<string, Dictionary<string, string>> strings = Load();
    public static string Language { get; set; } = "ru";
    public static IReadOnlyDictionary<string, string> Keys(string lang) => strings[lang];

    public static string T(string key, params object[] args)
    {
        if (!strings[Language].TryGetValue(key, out string format) &&
            !strings["en"].TryGetValue(key, out format)) return key;
        return args == null || args.Length == 0 ? format : string.Format(CultureInfo.CurrentCulture, format, args);
    }

    private static Dictionary<string, Dictionary<string, string>> Load()
    {
        var asm = typeof(Loc).Assembly;
        var result = new Dictionary<string, Dictionary<string, string>>();
        foreach (var lang in new[] { "ru", "kk", "en" })
        {
            var dict = result[lang] = new Dictionary<string, string>();
            foreach (var name in asm.GetManifestResourceNames().Where(n => n.EndsWith("." + lang + ".tsv", StringComparison.Ordinal)))
            {
                using var reader = new StreamReader(asm.GetManifestResourceStream(name), Encoding.UTF8);
                while (reader.ReadLine() is string line)
                {
                    var i = line.IndexOf('\t');
                    if (i > 0) dict.Add(line.Substring(0, i), line.Substring(i + 1).Replace("\\n", "\n"));
                }
            }
        }
        return result;
    }
}
