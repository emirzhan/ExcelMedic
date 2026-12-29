using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace ExcelMedic;

public static partial class Files
{
    // Keep the source enumerator open across chunk boundaries. Only the header
    // and current record stay resident while each completed file is verified.
    public static (long Parts, long Rows) SplitDelimited(string source, string directory, long rowsPerFile,
        CancellationToken token = default, Action<long, long> progress = null)
    {
        token.ThrowIfCancellationRequested();
        if (rowsPerFile <= 0) throw new ArgumentOutOfRangeException(nameof(rowsPerFile));
        string ext = Path.GetExtension(source).ToLowerInvariant();
        if (ext != ".csv" && ext != ".tsv") throw new NotSupportedException("Select CSV or TSV.");
        if (File.Exists(directory) || Directory.Exists(directory)) throw new IOException("Choose a new output directory.");

        using var records = ReadDelimited(source, token).GetEnumerator();
        if (!records.MoveNext()) throw new InvalidDataException("No header row.");
        var header = records.Current;
        char separator = ext == ".tsv" ? '\t' : ',';
        bool more = records.MoveNext();
        long parts = 0, total = 0;
        Directory.CreateDirectory(directory);

        void WriteRow(TextWriter writer, string[] fields)
        {
            token.ThrowIfCancellationRequested();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i > 0) writer.Write(separator);
                writer.Write(Escape(fields[i], separator));
            }
            writer.WriteLine();
        }

        do
        {
            long rows = 0;
            string name = "part-" + (parts + 1).ToString("D6", CultureInfo.InvariantCulture) + ext;
            WriteNew(Path.Combine(directory, name), stream =>
            {
                using var writer = new StreamWriter(stream, new UTF8Encoding(true, true), 65536, true);
                WriteRow(writer, header);
                while (more)
                {
                    WriteRow(writer, records.Current);
                    if (++rows == rowsPerFile) break;
                    more = records.MoveNext();
                }
            }, temp =>
            {
                using var check = ReadDelimited(temp, token, "utf-8 bom", separator).GetEnumerator();
                if (!check.MoveNext() || !check.Current.SequenceEqual(header.Select(SafeField)))
                    throw new InvalidDataException("Header mismatch.");
                long count = 0;
                while (check.MoveNext()) count++;
                if (count != rows) throw new InvalidDataException("Row count mismatch.");
            }, token);
            total += rows;
            parts++;
            progress?.Invoke(parts, total);
            token.ThrowIfCancellationRequested();
            if (more) more = records.MoveNext();
        } while (more);
        return (parts, total);
    }
}
