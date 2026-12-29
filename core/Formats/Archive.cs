using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace ExcelMedic;

public static partial class Files
{
    const long MaxPart = 1024L << 20;
    const long MaxPackage = 2048L << 20;
    const int MaxParts = 20000;

    static void CheckName(string path)
    {
        if (string.IsNullOrEmpty(path) || path.StartsWith("/", StringComparison.Ordinal) ||
            path.IndexOfAny(new[] { '\\', ':', '\0' }) >= 0 || path.Split('/').Any(s => s == ".." || s == "."))
            throw new InvalidDataException("Unsafe ZIP member name.");
    }

    static void ValidateZip(ZipArchive zip, CancellationToken token)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        long bytes = 0;
        if (zip.Entries.Count > MaxParts) throw new InvalidDataException("ZIP member count.");
        foreach (var entry in zip.Entries)
        {
            token.ThrowIfCancellationRequested();
            CheckName(entry.FullName);
            if (!names.Add(entry.FullName)) throw new InvalidDataException("Duplicate ZIP member.");
            if (entry.Length < 0 || entry.CompressedLength < 0 || entry.Length > MaxPart ||
                (bytes += entry.Length) > MaxPackage ||
                (entry.Length > 4 << 20 && entry.Length / Math.Max(1, entry.CompressedLength) > 300))
                throw new InvalidDataException("ZIP decompression budget.");
        }
    }

    // ZipArchive on .NET Framework does not enforce the declared expanded size.
    sealed class LimitedStream : Stream
    {
        readonly Stream input;
        readonly long expected;
        readonly CancellationToken token;
        long read;

        public LimitedStream(Stream input, long expected, CancellationToken token)
        {
            this.input = input;
            this.expected = expected;
            this.token = token;
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            token.ThrowIfCancellationRequested();
            int n = input.Read(buffer, offset, (int)Math.Min(count, expected - read + 1));
            read += n;
            if (read > expected || (n == 0 && count > 0 && read != expected))
                throw new InvalidDataException("ZIP member size mismatch.");
            return n;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) input.Dispose();
            base.Dispose(disposing);
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => expected;
        public override long Position { get => read; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    static Stream Input(ZipArchiveEntry entry, CancellationToken token)
        => new LimitedStream(entry.Open(), entry.Length, token);

    static XmlReader Xml(ZipArchiveEntry entry, CancellationToken token)
        => XmlReader.Create(Input(entry, token), new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxPart,
            CloseInput = true
        });

    static XElement Element(XmlReader reader, long limit = 16L << 20)
    {
        // Do not materialize arbitrary-depth XML, even inside one row.
        using var sub = reader.ReadSubtree();
        long cost = 0;
        XElement root = null, parent = null;
        while (sub.Read())
        {
            cost += 96L + 2L * sub.Value.Length;
            if (sub.Depth > 64 || cost > limit) throw new InvalidDataException("XML subtree exceeds budget.");
            if (sub.NodeType == XmlNodeType.Element)
            {
                XElement node = new XElement(XName.Get(sub.LocalName, sub.NamespaceURI));
                bool empty = sub.IsEmptyElement;
                if (sub.MoveToFirstAttribute())
                {
                    do
                    {
                        cost += 96L + 2L * sub.Value.Length;
                        XName name = sub.Name == "xmlns" ? "xmlns" : XName.Get(sub.LocalName, sub.NamespaceURI);
                        node.SetAttributeValue(name, sub.Value);
                    } while (sub.MoveToNextAttribute());
                    sub.MoveToElement();
                }
                if (parent == null) root = node;
                else parent.Add(node);
                if (!empty) parent = node;
            }
            else if (sub.NodeType == XmlNodeType.EndElement) parent = parent?.Parent;
            else if (sub.NodeType == XmlNodeType.Text || sub.NodeType == XmlNodeType.Whitespace ||
                sub.NodeType == XmlNodeType.SignificantWhitespace || sub.NodeType == XmlNodeType.CDATA)
                parent?.Add(new XText(sub.Value));
            else if (sub.NodeType == XmlNodeType.Comment)
                parent?.Add(new XComment(sub.Value));
        }
        return root ?? throw new InvalidDataException("Missing XML element.");
    }

    static XElement SmallPart(ZipArchive zip, string part, CancellationToken token)
    {
        var entry = zip.GetEntry(part) ?? throw new InvalidDataException("Missing part: " + part);
        using var reader = Xml(entry, token);
        reader.MoveToContent();
        var result = Element(reader, 64L << 20);
        while (reader.Read()) { }
        return result;
    }

    static void CopyMember(ZipArchiveEntry source, ZipArchive target, CancellationToken token)
    {
        using var input = Input(source, token);
        using var output = target.CreateEntry(source.FullName, CompressionLevel.Optimal).Open();
        input.CopyTo(output);
    }

    // Incomplete central directory: salvage only complete stored/deflate members
    // with explicit sizes. Never extract member paths to disk or read encrypted data.
    static Stream Reindex(Stream source, CancellationToken token)
    {
        source.Position = 0;
        using var binary = new BinaryReader(source, Encoding.UTF8, true);
        var output = new MemoryStream();
        long total = 0;
        int count = 0;
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true))
        {
            while (source.Length - source.Position >= 30 && binary.ReadUInt32() == 0x04034b50)
            {
                token.ThrowIfCancellationRequested();
                binary.ReadUInt16();
                int flags = binary.ReadUInt16(), method = binary.ReadUInt16();
                source.Position += 8;
                long compressed = binary.ReadUInt32(), expanded = binary.ReadUInt32();
                int nameLength = binary.ReadUInt16(), extras = binary.ReadUInt16();
                if ((flags & 1) != 0) throw new InvalidDataException("Encrypted ZIP.");
                if ((flags & 8) != 0 || compressed == uint.MaxValue ||
                    nameLength + extras + compressed > source.Length - source.Position) break;
                if (++count > MaxParts || (total += expanded) > 256L << 20 || compressed > 256L << 20 ||
                    expanded / Math.Max(1, compressed) > 300)
                    throw new InvalidDataException("Recovery budget.");
                string name = Encoding.UTF8.GetString(binary.ReadBytes(nameLength));
                CheckName(name);
                source.Position += extras;
                long next = source.Position + compressed;
                if (method == 0 || method == 8)
                {
                    using var bytes = new MemoryStream(binary.ReadBytes((int)compressed));
                    using Stream input = method == 8 ? new DeflateStream(bytes, CompressionMode.Decompress) : bytes;
                    using var guarded = new LimitedStream(input, expanded, token);
                    using var member = zip.CreateEntry(name).Open();
                    guarded.CopyTo(member);
                }
                source.Position = next;
            }
        }
        if (count == 0) throw new InvalidDataException("No readable local headers.");
        output.Position = 0;
        return output;
    }
}
