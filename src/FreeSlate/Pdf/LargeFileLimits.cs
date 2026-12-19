using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000-1 C.2. The table length rule applies even when the last
    // object fits in ten decimal places and only the trailer crosses the
    // boundary. A cross-reference stream can instead use wider addresses.
    // Avoid loading a large file merely to distinguish these two cases.
    internal static void CheckClassicLength(Stream source, long length, PdfDiagnostics report)
    {
        if (length <= 10_000_000_000L || !source.CanRead) return;
        long start = source.Position;
        bool table = false;
        byte[] At(long offset, int count)
        {
            report.Cancellation.ThrowIfCancellationRequested();
            if (offset < 0 || offset >= length) throw new InvalidDataException("Invalid large-file offset.");
            source.Position = start + offset;
            byte[] data = new byte[(int)Math.Min(count,length-offset)];
            source.ReadExactly(data);
            return data;
        }

        // Skip entire subsections by their row count, including directories
        // larger than the normal input budget. Require a matching live root
        // in this table before relying on the absence of a catalog upgrade.
        string? CatalogVersion(long position, string header)
        {
            const int block = 65536;
            var ranges = new List<(int First,int Count,long Offset)>();
            for (int i=0;i<64;i++)
            {
                var bytes = At(position,64);
                var part = new Lexer(bytes);
                if (part.Take("trailer"u8)) break;
                int first = part.Integer(), count = part.Integer();
                if (count < 1 || part.Peek is not (10 or 13)) return null;
                if (part.Peek == 13) part.Position++;
                if (part.Peek == 10) part.Position++;
                position += part.Position;
                ranges.Add((first,count,position));
                position = checked(position+20L*count);
            }
            var directory = new Lexer(At(position,block));
            if (!directory.Take("trailer"u8) || directory.Read() is not Dict trailer ||
                trailer.Get("XRefStm") != null || trailer.Get("Root") is not Reference root) return null;
            foreach (var (first,count,address) in ranges)
            {
                int row = root.Id-first;
                if (row < 0 || row >= count) continue;
                var entry = At(address+20L*row,20);
                if (entry.Length != 20 || entry[17] != 'n' ||
                    !long.TryParse(entry.AsSpan(0,10),NumberStyles.None,CultureInfo.InvariantCulture,out long offset) ||
                    !int.TryParse(entry.AsSpan(11,5),NumberStyles.None,CultureInfo.InvariantCulture,out int gen) ||
                    gen != root.Generation) return null;
                var obj = new Lexer(At(offset,block));
                if (obj.Identifier() != root.Id || obj.Identifier() != gen || !obj.Take("obj"u8) ||
                    obj.Read() is not Dict catalog || catalog.Get("Type") is not "Catalog" ||
                    !obj.Take("endobj"u8)) return null;
                if (catalog.Get("Version") == null) return header;
                if (catalog.Get("Version") is not string version || !IsVersion(version)) return null;
                return string.CompareOrdinal(version,header) > 0 ? version : header;
            }
            return null;
        }

        try
        {
            var head = At(0,9);
            string header = Encoding.ASCII.GetString(head,5,3);
            if (!head.AsSpan().StartsWith("%PDF-"u8) || head[8] is not (10 or 13) || !IsVersion(header)) return;
            report.Header = header;
            ReadOnlySpan<byte> end = At(length-1024,1024);
            end = end.TrimEnd("\r\n"u8);
            int marker = end.LastIndexOf("startxref"u8);
            if (marker < 1 || marker+9 >= end.Length-5 || !end.EndsWith("%%EOF"u8) ||
                !long.TryParse(end[(marker+9)..^5].Trim("\r\n"u8),NumberStyles.None,CultureInfo.InvariantCulture,
                    out long offset)) return;
            var index = At(offset,5);
            if (index.Length != 5 || !index.AsSpan().StartsWith("xref"u8) || index[4] is not (10 or 13)) return;
            table = true;
            if (header == "2.0") report.SetEdition(header);
            else if (CatalogVersion(offset+4,header) is { } effective) report.SetEdition(effective);
        }
        catch (Exception ex) when (ex is IOException || PdfDiagnostics.CanReport(ex))
        {
            // The complete read will still report the processing limit.
        }
        finally { source.Position = start; }

        if (!table) return;
        const string message = "A file with a classic cross-reference table exceeds ten billion bytes.";
        if (report.Effective?.StartsWith("1.",StringComparison.Ordinal) == true)
            report.Add("C.2","ClassicTableSize",message);
        else report.Advise("ClassicTableSize",message+" Prefer a cross-reference stream.",clause:"C.4");
    }
}
