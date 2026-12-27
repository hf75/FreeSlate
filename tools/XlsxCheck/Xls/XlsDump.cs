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

    /// <summary>Lists what the shapes of an .xls file say of themselves: each with its sheet, the cell of its note, its form and all its properties, those with data by their length and first bytes.</summary>
    public static int Shapes(string path, bool onlyNotes)
    {
        var book = XlsFile.Read(File.ReadAllBytes(path), null);
        var number = 0;
        foreach (var sheet in book.Sheets)
        {
            number++;
            var notes = sheet.Notes.GroupBy(n => n.ObjectId).ToDictionary(g => g.Key, g => g.First());
            List(sheet.Drawing.Shapes());

            void List(List<ArtShape> shapes)
            {
                foreach (var shape in shapes)
                {
                    var note = shape.Object is { Kind: XlsObject.Note } o ? notes.GetValueOrDefault(o.Id) : null;
                    if (note != null || !onlyNotes)
                    {
                        var said = Enumerable.Range(0, 0x4000).Where(shape.Properties.Has).Select(id =>
                            $"{id:X3}={(shape.Properties.Data(id) is { } data ? $"<{data.Length}:{Convert.ToHexString(data.AsSpan(0, Math.Min(data.Length, 200)))}>" : shape.Properties[id]!.Value.ToString("X", CultureInfo.InvariantCulture))}");
                        Console.WriteLine($"{number} {(note != null ? new FreeSlate.Xlsx.CellRef(note.Row, note.Column).ToString() : "-")} form {shape.Form} {string.Join(' ', said)}");
                    }
                    if (shape.Shapes != null)
                        List(shape.Shapes);
                }
            }
        }
        return 0;
    }
}
