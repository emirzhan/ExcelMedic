using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace ExcelMedic;

public static partial class Files
{
    private const int MaxField = 16 * 1024 * 1024;
    private const int MaxRecord = 64 * 1024 * 1024;

    static Files()
    {
#if NETCOREAPP
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
#endif
    }

    static Encoding Charset(string name)
    {
        switch ((name ?? "").Trim().ToLowerInvariant().Replace("_", "-"))
        {
            case "":
            case "utf-8 bom":
            case "utf-8-bom":
            case "utf8bom": return new UTF8Encoding(true, true);
            case "utf-8":
            case "utf8": return new UTF8Encoding(false, true);
            case "utf-16":
            case "utf-16le":
            case "utf16": return new UnicodeEncoding(false, true, true);
            case "utf-16be": return new UnicodeEncoding(true, true, true);
            case "1251":
            case "cp1251":
            case "windows-1251":
                return Encoding.GetEncoding(1251, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback);
            default: throw new NotSupportedException("Encoding: " + name);
        }
    }

    static Encoding DetectEncoding(Stream stream, CancellationToken token)
    {
        byte[] bytes = new byte[65536];
        char[] chars = new char[bytes.Length + 2];
        Decoder utf8 = new UTF8Encoding(false, true).GetDecoder();
        try
        {
            int count;
            do
            {
                token.ThrowIfCancellationRequested();
                count = stream.Read(bytes, 0, bytes.Length);
                if (stream.Position == count)
                {
                    if (count >= 3 && bytes[0] == 239 && bytes[1] == 187 && bytes[2] == 191)
                        return Charset("utf-8 bom");
                    if (count >= 2 && bytes[0] == 255 && bytes[1] == 254) return Charset("utf-16");
                    if (count >= 2 && bytes[0] == 254 && bytes[1] == 255) return Charset("utf-16be");
                }
                utf8.GetChars(bytes, 0, count, chars, 0, count == 0);
            } while (count != 0);
            return Charset("utf-8");
        }
        catch (DecoderFallbackException) { return Charset("windows-1251"); }
        finally { stream.Position = 0; }
    }

    static char DetectDelimiter(Stream stream, Encoding encoding)
    {
        char[] choices = { ',', ';', '\t', '|' };
        int[] counts = new int[4];
        int[] lines = new int[4];
        int[] sums = new int[4];
        bool quoted = false;
        using (var reader = new StreamReader(stream, encoding, false, 4096, true))
        {
            int n = 0;
            for (int i = 0; i < 65536 && n < 32; i++)
            {
                int c = reader.Read();
                if (c == '"') quoted = !quoted;
                if (!quoted && (c == '\r' || c == '\n' || c < 0))
                {
                    if (c == '\r' && reader.Peek() == '\n') reader.Read();
                    for (int j = 0; j < 4; j++)
                    {
                        if (counts[j] > 0) lines[j]++;
                        sums[j] += counts[j];
                        counts[j] = 0;
                    }
                    n++;
                }
                if (c < 0) break;
                if (!quoted) for (int j = 0; j < 4; j++) if (choices[j] == c) counts[j]++;
            }
        }
        stream.Position = 0;
        int best = 0;
        for (int j = 1; j < 4; j++)
            if (lines[j] > lines[best] || (lines[j] == lines[best] && sums[j] > sums[best])) best = j;
        return choices[best];
    }

    static char Delimiter(string path, char delimiter)
    {
        switch (delimiter)
        {
            case '\0': return Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase) ? '\t' : ',';
            case ',': case '\t': case ';': case '|': return delimiter;
            default: throw new ArgumentException("Delimiter: comma, semicolon, tab or |");
        }
    }

    public static IEnumerable<string[]> ReadDelimited(string path, CancellationToken token = default,
        string encoding = null, char delimiter = '\0') => Delimited(path, token, encoding, delimiter, null);

    static IEnumerable<string[]> Delimited(string path, CancellationToken token, string encoding, char delimiter, Book book)
    {
        using var stream = File.OpenRead(path);
        var charset = string.IsNullOrEmpty(encoding) ? DetectEncoding(stream, token) : Charset(encoding);
        char sep = delimiter != '\0' || Path.GetExtension(path).Equals(".tsv", StringComparison.OrdinalIgnoreCase)
            ? Delimiter(path, delimiter) : DetectDelimiter(stream, charset);
        if (book != null)
        {
            book.EncodingName = charset.WebName + (charset.CodePage == 65001 && charset.GetPreamble().Length > 0 ? " BOM" : "");
            book.Delimiter = sep;
        }

        using var reader = new StreamReader(stream, charset, false, 65536);
        var field = new StringBuilder();
        var fields = new List<string>();
        bool quoted = false, ended = false;
        int length = 0, number = 1;
        while (true)
        {
            if ((length & 16383) == 0) token.ThrowIfCancellationRequested();
            int c = reader.Read();
            if (c < 0 && length == 0) yield break;
            if (++length > MaxRecord || field.Length > MaxField || fields.Count > 1048576)
                throw new InvalidDataException("Record exceeds memory budget.");
            if (c == 0) throw new InvalidDataException("Binary content or incorrect encoding.");
            if (quoted)
            {
                if (c < 0) throw new InvalidDataException("Unclosed quote at record " + number);
                if (c == '"')
                {
                    if (reader.Peek() == '"') { reader.Read(); field.Append('"'); }
                    else { ended = true; quoted = false; }
                }
                else field.Append((char)c);
            }
            else if (c == sep || c == '\r' || c == '\n' || c < 0)
            {
                fields.Add(field.ToString());
                field.Clear();
                ended = false;
                if (c == sep) continue;
                if (c == '\r' && reader.Peek() == '\n') reader.Read();
                yield return fields.ToArray();
                if (c < 0) yield break;
                fields.Clear();
                length = 0;
                number++;
            }
            else if (ended) throw new InvalidDataException("After closing quote at record " + number);
            else if (field.Length == 0 && c == '"') quoted = true;
            else field.Append((char)c);
        }
    }

    // Neutralise formula prefixes, including ones hidden by whitespace or a BOM.
    public static string SafeField(string value)
    {
        if (string.IsNullOrEmpty(value)) return "";
        int i = 0;
        while (i < value.Length && (char.IsWhiteSpace(value[i]) || char.IsControl(value[i])
            || char.GetUnicodeCategory(value[i]) == UnicodeCategory.Format)) i++;
        if (i == value.Length || "=+-@\uFF1D\uFF0B\uFF0D\uFF20".IndexOf(value[i]) < 0) return value;
        if (i == 0 && value[0] == '-' && decimal.TryParse(value, NumberStyles.AllowLeadingSign |
            NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out _))
            return value;
        return "'" + value;
    }

    public static string Escape(string value, char delimiter)
    {
        value = SafeField(value);
        if (value.IndexOf(delimiter) < 0 && value.IndexOf('"') < 0 && value.IndexOf('\n') < 0 &&
            value.IndexOf('\r') < 0 && value.IndexOf(',') < 0 && value.IndexOf(';') < 0 &&
            value.IndexOf('\t') < 0 && value.IndexOf('|') < 0)
            return value;
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    static string Plain(Row row, int column)
    {
        var info = row.Info(column);
        return !string.IsNullOrEmpty(info?.Formula) ? "=" + info.Formula : row[column] ?? "";
    }

    static void SaveDelimited(Sheet sheet, string path, CancellationToken token, string encoding, char delimiter)
    {
        char sep = Delimiter(path, delimiter);
        var charset = Charset(encoding);
        WriteNew(path, stream =>
        {
            using var writer = new StreamWriter(stream, charset, 65536, true);
            foreach (var row in sheet.Rows)
            {
                token.ThrowIfCancellationRequested();
                for (int c = 0; c < row.Values.Length; c++)
                {
                    if (c > 0) writer.Write(sep);
                    writer.Write(Escape(Plain(row, c), sep));
                }
                writer.WriteLine();
            }
        }, temp =>
        {
            int r = 0;
            foreach (var fields in ReadDelimited(temp, token, encoding ?? "utf-8 bom", sep))
            {
                if (r >= sheet.Rows.Count) throw new InvalidDataException("Extra record after export.");
                Row row = sheet.Rows[r++];
                if (Math.Max(1, row.Values.Length) != fields.Length) throw new InvalidDataException("Record length changed.");
                for (int c = 0; c < fields.Length; c++)
                    if (fields[c] != SafeField(Plain(row, c))) throw new InvalidDataException("Data changed on export.");
            }
            if (r != sheet.Rows.Count) throw new InvalidDataException("Missing records.");
        }, token);
    }
}
