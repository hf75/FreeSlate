using System.IO.Compression;
using System.Text;
using FreeSlate.Xlsx.Xlsb;

namespace XlsxCheck.Checks;

/// <summary>
/// Lists what a binary workbook (.xlsb) holds, for reading what Excel writes: its parts, and for each binary part its
/// records one to a line, with their names ([MS-XLSB] 2.3.2) and their bytes. Begin and end records indent what they hold.
/// </summary>
public static class XlsbDump
{
    public static int Run(string path, string? only, int bytes)
    {
        using var zip = ZipFile.OpenRead(path);
        foreach (var entry in zip.Entries.OrderBy(e => e.FullName, StringComparer.Ordinal))
        {
            if (only != null && !entry.FullName.Contains(only, StringComparison.OrdinalIgnoreCase))
                continue;
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            var data = buffer.ToArray();
            Console.WriteLine($"== {entry.FullName} ({data.Length} bytes)");
            if (!entry.FullName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) || entry.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)
                || entry.FullName.Contains("printerSettings", StringComparison.OrdinalIgnoreCase) || entry.FullName.Contains("embeddings", StringComparison.OrdinalIgnoreCase))
            {
                if (only != null && !entry.FullName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
                    Console.WriteLine(Encoding.UTF8.GetString(data));
                continue;
            }
            Records(data, bytes);
        }
        return 0;
    }

    static void Records(byte[] data, int bytes)
    {
        var reader = new RecordReader(data);
        var depth = 0;
        try
        {
            while (reader.Read())
            {
                var name = XlsbRecordNames.Name(reader.Type);
                if (name.StartsWith("BrtEnd", StringComparison.Ordinal) || name is "BrtFRTEnd" or "BrtACEnd")
                    depth = Math.Max(0, depth - 1);
                var hex = Convert.ToHexString(reader.Bytes[..Math.Min(bytes, reader.Length)]);
                if (reader.Length > bytes)
                    hex += "…";
                Console.WriteLine($"{reader.Offset,8} {new string(' ', depth * 2)}{name} [{reader.Length}] {Spaced(hex)}{Texts(reader.Bytes)}");
                if (name.StartsWith("BrtBegin", StringComparison.Ordinal) || name is "BrtFRTBegin" or "BrtACBegin")
                    depth++;
            }
        }
        catch (InvalidDataException e)
        {
            Console.WriteLine($"   damaged: {e.Message}");
        }
    }

    static string Spaced(string hex)
    {
        var result = new StringBuilder(hex.Length + hex.Length / 8);
        for (var i = 0; i < hex.Length; i += 8)
        {
            if (i > 0)
                result.Append(' ');
            result.Append(hex, i, Math.Min(8, hex.Length - i));
        }
        return result.ToString();
    }

    /// <summary>The runs of readable UTF-16 characters in a record, for telling texts at a glance.</summary>
    static string Texts(ReadOnlySpan<byte> data)
    {
        var found = new List<string>();
        var run = new StringBuilder();
        for (var start = 0; start < 2; start++)
        {
            run.Clear();
            for (var i = start; i + 1 < data.Length; i += 2)
            {
                var c = (char)(data[i] | data[i + 1] << 8);
                if (c >= 0x20 && c < 0x7F || c >= 0xA0 && c < 0x3000)
                    run.Append(c);
                else
                {
                    if (run.Length >= 3)
                        found.Add(run.ToString());
                    run.Clear();
                }
            }
            if (run.Length >= 3)
                found.Add(run.ToString());
        }
        return found.Count == 0 ? "" : "  \"" + string.Join("\" \"", found.Take(6)) + "\"";
    }
}
