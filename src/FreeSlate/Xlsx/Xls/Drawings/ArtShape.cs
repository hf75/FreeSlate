using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The properties of a shape of Office Art ([MS-ODRAW] 2.3): numbers by their identifier, some with data behind them.
/// The lines of switches (identifiers that end in 0x3F) hold a bit for each switch and one above it that says whether
/// the shape sets it at all.
/// </summary>
sealed class ArtProperties
{
    readonly Dictionary<int, int> values = [];
    readonly Dictionary<int, byte[]> data = [];

    /// <summary>The names of the patterns the fill and the line are made of, where a file gives their numbers and no pictures of them.</summary>
    public string? FillPattern, LinePattern;

    /// <summary>The value of a property, or null where the shape does not have it.</summary>
    public int? this[int id]
    {
        get => values.TryGetValue(id, out var value) ? value : null;
        set => values[id] = value ?? 0;
    }

    public bool Has(int id) => values.ContainsKey(id);

    public byte[]? Data(int id) => data.GetValueOrDefault(id);

    /// <summary>A text (UTF-16 up to its zero); null where there is none or an empty one.</summary>
    public string? Text(int id)
    {
        if (data.GetValueOrDefault(id) is not { Length: >= 2 } bytes)
            return null;
        var text = Encoding.Unicode.GetString(bytes, 0, bytes.Length & ~1);
        var end = text.IndexOf('\0');
        text = end >= 0 ? text[..end] : text;
        return text.Length > 0 ? text : null;
    }

    /// <summary>A switch of a line of them, or null where the shape does not set it.</summary>
    public bool? Switch(int id, int bit) => values.TryGetValue(id, out var value) && (value >> bit + 16 & 1) != 0 ? (value >> bit & 1) != 0 : null;

    public void Put(int id, int value) => values[id] = value;

    public void Remove(int id) => values.Remove(id);

    /// <summary>A property with data behind it.</summary>
    public void Put(int id, byte[] value) => (values[id], data[id]) = (value.Length, value);

    public void Put(int id, string text) => Put(id, Encoding.Unicode.GetBytes(text));

    public void Set(int id, int bit, bool value) =>
        values[id] = values.GetValueOrDefault(id) & ~(1 << bit) | 1 << bit + 16 | (value ? 1 << bit : 0);

    /// <summary>Adds the properties of a table record ([MS-ODRAW] 2.2.9): six bytes each, then the data of those that have some, in order.</summary>
    public void Add(ReadOnlySpan<byte> table, int count)
    {
        var at = count * 6;
        for (var i = 0; i < count && i * 6 + 6 <= table.Length; i++)
        {
            var kind = BinaryPrimitives.ReadUInt16LittleEndian(table[(i * 6)..]);
            var value = BinaryPrimitives.ReadInt32LittleEndian(table[(i * 6 + 2)..]);
            var id = kind & 0x3FFF;
            if ((kind & 0x8000) != 0)
            {
                if (value < 0 || at > table.Length || value > table.Length - at)
                    break;
                data[id] = table.Slice(at, value).ToArray();
                at += value;
                values[id] = value;
            }
            else if ((id & 0x3F) == 0x3F && values.TryGetValue(id, out var before))
            {
                // The second and third tables set other switches of the same line.
                var set = value >> 16 & 0xFFFF;
                values[id] = before & ~set & 0xFFFF | value & set | (before >> 16 & 0xFFFF | set) << 16;
            }
            else
                values[id] = value;
        }
    }
}

/// <summary>Where a shape stands on a sheet: between two corners in cells, as parts of 1,024 of a column's width and 256 of a row's height.</summary>
readonly record struct ArtAnchor(int Flags, int Column1, int Dx1, int Row1, int Dy1, int Column2, int Dx2, int Row2, int Dy2);

/// <summary>A shape of a drawing or a group of them ([MS-ODRAW] 2.2.14, 2.2.16).</summary>
sealed class ArtShape
{
    /// <summary>The number of its form among Office Art's own (MSOSPT; 0 one with a path of its own, 1 a rectangle, 75 a picture, 201 a control, 202 a text box).</summary>
    public int Form;
    public int Id, Flags;
    public ArtProperties Properties = new();
    public ArtAnchor? Anchor;

    /// <summary>The corners in the coordinates of the group it is in.</summary>
    public (int Left, int Top, int Right, int Bottom)? Child;

    /// <summary>For a group: the corners of its own coordinates, and the shapes in it.</summary>
    public (int Left, int Top, int Right, int Bottom) Space;
    public List<ArtShape>? Shapes;

    /// <summary>The object of the sheet the shape shows, and its text.</summary>
    public XlsObject? Object;
    public XlsTextBox? Text;

    /// <summary>The picture of a shape from before the workbook's store of pictures.</summary>
    public ArtPicture? Picture;

    /// <summary>For a line that is tied to other shapes: the number of the shape it begins and ends at, and which of its points.</summary>
    public (int Shape, int Site)? Start, End;

    public bool FlipHorizontal => (Flags & 0x40) != 0;
    public bool FlipVertical => (Flags & 0x80) != 0;
    public bool Deleted => (Flags & 0x08) != 0;
}

/// <summary>The drawing of a sheet: the shapes of its records ([MS-ODRAW] 2.2.13), from the hindmost to the foremost.</summary>
static class ArtDrawing
{
    /// <summary>How deep groups may lie in groups.</summary>
    const int Deepest = 50;

    /// <summary>
    /// The shapes of a drawing. The records of its objects and texts stand among the pieces of the drawing in the file:
    /// each belongs to the shape whose record ends where the piece before it did.
    /// </summary>
    public static List<ArtShape> Read(byte[] drawing, IReadOnlyList<XlsObject> objects, IReadOnlyList<XlsTextBox> texts)
    {
        var shapes = new List<ArtShape>();
        var reader = new Reader(drawing, objects, texts);
        reader.Container(0, drawing.Length, shapes, 0);
        // The drawing's own group holds all the others; it is no shape.
        if (shapes is [{ Shapes: { } all }])
            shapes = all;
        if (reader.Rules.Count > 0)
            Tie(shapes, reader.Rules);
        return shapes;
    }

    /// <summary>Gives the lines between shapes the ends the drawing's rules tell ([MS-ODRAW] 2.2.36).</summary>
    static void Tie(List<ArtShape> shapes, Dictionary<int, ((int, int)?, (int, int)?)> rules)
    {
        foreach (var shape in shapes)
        {
            if (shape.Shapes != null)
                Tie(shape.Shapes, rules);
            else if (rules.TryGetValue(shape.Id, out var ends))
                (shape.Start, shape.End) = ends;
        }
    }

    ref struct Reader(byte[] drawing, IReadOnlyList<XlsObject> objects, IReadOnlyList<XlsTextBox> texts)
    {
        readonly Dictionary<int, XlsObject> objects = Places(objects, o => o.Place);
        readonly Dictionary<int, XlsTextBox> texts = Places(texts, t => t.Place);

        /// <summary>The ends of the lines between shapes by the numbers of the lines.</summary>
        public readonly Dictionary<int, ((int, int)?, (int, int)?)> Rules = [];

        static Dictionary<int, T> Places<T>(IReadOnlyList<T> items, Func<T, int> place)
        {
            var places = new Dictionary<int, T>();
            foreach (var item in items)
                places.TryAdd(place(item), item);
            return places;
        }

        /// <summary>The records between two places: containers of shapes go in, single shapes are added.</summary>
        public void Container(int at, int end, List<ArtShape> shapes, int depth)
        {
            while (Record(ref at, end, out _, out var type, out var start, out var length))
            {
                switch (type)
                {
                    case 0xF002 or 0xF005:
                        if (depth < Deepest)
                            Container(start, start + length, shapes, depth + 1);
                        break;
                    case 0xF003:
                        if (depth < Deepest)
                        {
                            var inner = new List<ArtShape>();
                            Container(start, start + length, inner, depth + 1);
                            if (inner.Count == 0)
                                break;
                            // The first shape of a group's container is the group itself.
                            var group = inner[0];
                            group.Shapes = inner[1..];
                            shapes.Add(group);
                        }
                        break;
                    case 0xF004:
                        shapes.Add(Shape(start, start + length));
                        break;
                    case 0xF012 when length >= 24:
                    {
                        // The rule's number, the shapes at both ends, the line, the points of both shapes.
                        var rule = drawing.AsSpan(start, length);
                        int first = BinaryPrimitives.ReadInt32LittleEndian(rule[4..]), second = BinaryPrimitives.ReadInt32LittleEndian(rule[8..]);
                        Rules[BinaryPrimitives.ReadInt32LittleEndian(rule[12..])] = (
                            first != 0 ? (first, BinaryPrimitives.ReadInt32LittleEndian(rule[16..])) : null,
                            second != 0 ? (second, BinaryPrimitives.ReadInt32LittleEndian(rule[20..])) : null);
                        break;
                    }
                }
            }
        }

        ArtShape Shape(int at, int end)
        {
            var shape = new ArtShape();
            while (Record(ref at, end, out var kind, out var type, out var start, out var length))
            {
                var body = drawing.AsSpan(start, length);
                switch (type)
                {
                    case 0xF00A when length >= 8:
                        shape.Form = kind;
                        shape.Id = BinaryPrimitives.ReadInt32LittleEndian(body);
                        shape.Flags = BinaryPrimitives.ReadInt32LittleEndian(body[4..]);
                        break;
                    case 0xF009 when length >= 16:
                        shape.Space = Corners(body);
                        break;
                    case 0xF00F when length >= 16:
                        shape.Child = Corners(body);
                        break;
                    case 0xF00B or 0xF121 or 0xF122:
                        shape.Properties.Add(body, kind);
                        break;
                    case 0xF010 when length >= 18:
                        shape.Anchor = Anchor(body);
                        break;
                    case 0xF010 when length >= 8:
                        // A picture of a header tells no more than how large it is.
                        shape.Child = (0, 0, BinaryPrimitives.ReadInt32LittleEndian(body), BinaryPrimitives.ReadInt32LittleEndian(body[4..]));
                        break;
                    case 0xF011:
                        shape.Object = objects.GetValueOrDefault(start + length);
                        break;
                    case 0xF00D:
                        shape.Text = texts.GetValueOrDefault(start + length);
                        break;
                }
            }
            return shape;
        }

        static (int, int, int, int) Corners(ReadOnlySpan<byte> body) =>
            (BinaryPrimitives.ReadInt32LittleEndian(body), BinaryPrimitives.ReadInt32LittleEndian(body[4..]), BinaryPrimitives.ReadInt32LittleEndian(body[8..]), BinaryPrimitives.ReadInt32LittleEndian(body[12..]));

        static ArtAnchor Anchor(ReadOnlySpan<byte> body)
        {
            Span<int> n = stackalloc int[9];
            for (var i = 0; i < 9; i++)
                n[i] = BinaryPrimitives.ReadUInt16LittleEndian(body[(i * 2)..]);
            return new ArtAnchor(n[0], n[1], n[2], n[3], n[4], n[5], n[6], n[7], n[8]);
        }

        readonly bool Record(ref int at, int end, out int kind, out int type, out int start, out int length)
        {
            (kind, type, start, length) = (0, 0, 0, 0);
            if (at + 8 > end)
                return false;
            var head = BinaryPrimitives.ReadUInt16LittleEndian(drawing.AsSpan(at));
            (kind, type) = (head >> 4, BinaryPrimitives.ReadUInt16LittleEndian(drawing.AsSpan(at + 2)));
            var size = BinaryPrimitives.ReadUInt32LittleEndian(drawing.AsSpan(at + 4));
            start = at + 8;
            length = (int)Math.Min(size, end - start);
            at = start + length;
            return true;
        }
    }
}
