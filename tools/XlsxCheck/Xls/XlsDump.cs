using System.Buffers.Binary;
using System.Globalization;
using FreeSlate.Xlsx.Xls;

namespace XlsxCheck.Xls;

/// <summary>
/// Lists the records of an .xls file's workbook stream: where each stands, its type, its length and its first bytes;
/// with types given (hexadecimal) only those, with all their bytes.
/// </summary>
public static class XlsDump
{
    public static int Run(string path, List<string> types)
    {
        var (bytes, name) = (File.ReadAllBytes(path), "the file itself");
        var stream = XlsFile.IsRecords(bytes) ? bytes : XlsFile.Stream(bytes, out name);
        var wanted = types.Select(t => int.Parse(t.Replace("0x", ""), NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToHashSet();
        Console.WriteLine($"{name}: {stream.Length} bytes");
        var depth = 0;
        for (var at = 0; at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            var body = stream.AsSpan(at + 4, Math.Min(size, stream.Length - at - 4));
            if (type is 0x0809 or 0x0409 or 0x0209 or 0x0009)
                depth++;
            if (wanted.Count == 0 || wanted.Contains(type))
            {
                var shown = wanted.Count == 0 ? body[..Math.Min(body.Length, 24)] : body;
                Console.WriteLine($"{new string(' ', 2 * Math.Max(0, depth - 1))}{at,8} {type:X4} {size,5}  {Convert.ToHexString(shown)}{(shown.Length < body.Length ? "…" : "")}");
            }
            if (type == 0x000A)
                depth--;
            at += 4 + size;
        }
        return 0;
    }
}
