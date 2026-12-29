using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;

namespace ExcelMedic;

public static partial class Files
{
    public static Book Open(string path, CancellationToken token = default, bool recover = false,
        string encoding = null, char delimiter = '\0')
    {
        token.ThrowIfCancellationRequested();
        var book = new Book { Source = Path.GetFullPath(path) };
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".xlsx":
            case ".xlsm":
                OpenOfficeXml(book, token, recover);
                break;
            case ".csv":
            case ".txt":
            case ".tsv":
                var sheet = new Sheet("Data");
                var budget = new Budget();
                foreach (var fields in Delimited(path, token, encoding, delimiter, book))
                {
                    budget.Charge(80L + 32L * fields.Length);
                    foreach (var text in fields) budget.Charge(text.Length * 2L);
                    sheet.Rows.Add(new Row(fields));
                }
                book.Sheets.Add(sheet);
                break;
            case ".json":
            case ".jsonl":
            case ".ndjson":
                ReadJson(book, token);
                break;
            case ".ods":
                ReadOds(book, token);
                break;
            default: throw new NotSupportedException(Path.GetExtension(path));
        }
        foreach (var s in book.Sheets) s.OriginalRows = s.Rows.Count;
        return book;
    }

    public static void Save(Book book, string path, CancellationToken token = default, int sheet = 0,
        string encoding = null, char delimiter = '\0', bool rebuild = false)
    {
        token.ThrowIfCancellationRequested();
        if (book.Sheets.Count == 0) throw new InvalidDataException("No sheets.");
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".csv":
            case ".tsv":
            case ".txt":
                SaveDelimited(book.Sheets[sheet], path, token, encoding, delimiter);
                break;
            case ".json":
            case ".jsonl":
            case ".ndjson":
                SaveJson(book.Sheets[sheet], path, token);
                break;
            case ".xlsx":
                bool keep = !rebuild && !book.Rebuild && !book.Recovered && !string.IsNullOrEmpty(book.SourceStamp);
                if (keep && (book.Signed || book.Protected ||
                    !Path.GetExtension(book.Source).Equals(".xlsx", StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("Cannot patch signed, protected or macro-enabled source. Choose data export.");
                SaveOfficeXml(book, path, token, keep);
                break;
            default: throw new NotSupportedException(Path.GetExtension(path));
        }
    }

    public static void WriteNew(string path, Action<Stream> writer, Action<string> verify = null,
        CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        path = Path.GetFullPath(path);
        if (File.Exists(path) || Directory.Exists(path)) throw new IOException("Destination exists.");
        if (Path.GetFileName(path).IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            throw new IOException("Invalid destination name.");
        string temp = Path.Combine(Path.GetDirectoryName(path), ".em-" + Guid.NewGuid().ToString("N") + Path.GetExtension(path));
        bool created = false;
        try
        {
            using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                created = true;
                writer(stream);
                if (stream.CanWrite) stream.Flush(true);
            }
            token.ThrowIfCancellationRequested();
            verify?.Invoke(temp);
            token.ThrowIfCancellationRequested();
            // Same directory and no replace, including a competing save after validation.
            File.Move(temp, path);
            created = false;
        }
        finally { if (created) File.Delete(temp); }
    }

    static string Stamp(Stream source, CancellationToken token)
    {
        using var hash = SHA256.Create();
        byte[] buffer = new byte[65536];
        int n;
        while ((n = source.Read(buffer, 0, buffer.Length)) > 0)
        {
            token.ThrowIfCancellationRequested();
            hash.TransformBlock(buffer, 0, n, null, 0);
        }
        hash.TransformFinalBlock(buffer, 0, 0);
        source.Position = 0;
        return Convert.ToBase64String(hash.Hash);
    }

    // Approximate memory of the editable model, independent of row count.
    // ReadDelimited is available for larger, sequential operations.
    sealed class Budget
    {
        long available = Environment.Is64BitProcess ? 1536L << 20 : 384L << 20;

        public void Charge(long size)
        {
            if (size < 0 || (available -= size) < 0)
                throw new InvalidDataException("Memory budget exceeded. Split the file or use streaming CSV.");
        }
    }
}
