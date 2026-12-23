using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// A set of properties as compound files keep them ([MS-OLEPS]): what a document says of itself, by numbers a format
/// gives them, and in a set of the user's own by names. Values are whole numbers (short, int), numbers, logical values,
/// texts, times in UTC, bytes, and lists of texts or of values.
/// </summary>
sealed class PropertySet(Guid format)
{
    /// <summary>The sets of Office's documents: the summary, what Office adds to it, and the user's own properties, which stand behind the second in one stream.</summary>
    public static readonly Guid Summary = new("F29F85E0-4FF9-1068-AB91-08002B27B3D9"), DocumentSummary = new("D5CDD502-2E9C-101B-9397-08002B2CF9AE"), Own = new("D5CDD505-2E9C-101B-9397-08002B2CF9AE");

    /// <summary>The names of the two streams they stand in.</summary>
    public const string SummaryStream = "\u0005SummaryInformation", DocumentSummaryStream = "\u0005DocumentSummaryInformation";

    const int Western = 1252, Utf8 = 65001;
    const int I2 = 2, I4 = 3, R8 = 5, Bool = 11, Variants = 12, UI4 = 19, Ansi = 30, Wide = 31, FileTime = 64, Blob = 65, Vector = 0x1000;

    /// <summary>What a set is of.</summary>
    public Guid Format { get; } = format;

    /// <summary>The values by their numbers, in the order they are written.</summary>
    public List<(uint Id, object Value)> Values { get; } = [];

    /// <summary>The names of the numbers; empty in a set whose format says what they mean.</summary>
    public Dictionary<uint, string> Names { get; } = [];

    /// <summary>The value of a number; null for none.</summary>
    public object? this[uint id] => Values.Find(v => v.Id == id).Value;

    // ------------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>The stream of one set or two.</summary>
    public static byte[] Write(params ReadOnlySpan<PropertySet> sets)
    {
        var bodies = new List<byte[]>();
        foreach (var set in sets)
            bodies.Add(set.Body());
        var stream = new List<byte>();
        U16(stream, 0xFFFE);
        U16(stream, 0);
        // A system of Windows' kind, version 10; no class.
        U32(stream, 0x0002_000A);
        stream.AddRange(new byte[16]);
        U32(stream, (uint)sets.Length);
        var place = 28 + 20 * sets.Length;
        for (var i = 0; i < sets.Length; i++)
        {
            stream.AddRange(sets[i].Format.ToByteArray());
            U32(stream, (uint)place);
            place += bodies[i].Length;
        }
        foreach (var body in bodies)
            stream.AddRange(body);
        return [.. stream];
    }

    static void U16(List<byte> output, int value)
    {
        output.Add((byte)value);
        output.Add((byte)(value >> 8));
    }

    static void U32(List<byte> output, uint value)
    {
        U16(output, (int)(value & 0xFFFF));
        U16(output, (int)(value >> 16));
    }

    static bool Plain(string text)
    {
        foreach (var c in text)
        {
            // What Windows' western code page has at the place Unicode has it.
            if (c is > '\u007F' and < '\u00A0' or > '\u00FF')
                return false;
        }
        return true;
    }

    byte[] Body()
    {
        // Texts are written in Windows' western code page where it has them all, otherwise in UTF-8, as Excel does.
        var texts = Values.SelectMany(v => v.Value switch { string text => [text], string[] several => several, object[] mixed => mixed.OfType<string>(), _ => Array.Empty<string>() });
        var plain = texts.Concat(Names.Values).All(Plain);
        byte[] Bytes(string text) => [.. plain ? Encoding.Latin1.GetBytes(text) : Encoding.UTF8.GetBytes(text), 0];

        void Value(List<byte> output, object value, bool typed)
        {
            void Type(int type)
            {
                if (typed)
                    U32(output, (uint)type);
            }
            switch (value)
            {
                case short number:
                    Type(I2);
                    U16(output, number);
                    U16(output, 0);
                    break;
                case int number:
                    Type(I4);
                    U32(output, (uint)number);
                    break;
                case double number:
                    Type(R8);
                    output.AddRange(BitConverter.GetBytes(number));
                    break;
                case bool logical:
                    Type(Bool);
                    U32(output, logical ? 0xFFFFu : 0);
                    break;
                case string text:
                    Type(Ansi);
                    var bytes = Bytes(text);
                    // A text of its own is padded with nothing to whole fours, in its length, too.
                    var length = typed ? (bytes.Length + 3) & ~3 : bytes.Length;
                    U32(output, (uint)length);
                    output.AddRange(bytes);
                    output.AddRange(new byte[length - bytes.Length]);
                    break;
                case DateTime time:
                    Type(FileTime);
                    output.AddRange(BitConverter.GetBytes(time.Year < 1601 ? 0 : time.ToUniversalTime().ToFileTimeUtc()));
                    break;
                case byte[] data:
                    Type(Blob);
                    U32(output, (uint)data.Length);
                    output.AddRange(data);
                    while (output.Count % 4 != 0)
                        output.Add(0);
                    break;
                case string[] list:
                    Type(Vector | Ansi);
                    U32(output, (uint)list.Length);
                    foreach (var one in list)
                        Value(output, one, false);
                    break;
                case object[] list:
                    Type(Vector | Variants);
                    U32(output, (uint)list.Length);
                    foreach (var one in list)
                    {
                        // Within a list a text is not padded, though its kind stands before it.
                        if (one is string inner)
                        {
                            U32(output, Ansi);
                            Value(output, inner, false);
                        }
                        else
                            Value(output, one, true);
                    }
                    break;
                default:
                    throw new NotSupportedException("No property has such a value.");
            }
        }

        var count = Values.Count + 1 + (Names.Count > 0 ? 1 : 0);
        var (table, body) = (new List<byte>(), new List<byte>());
        var begins = 8 + 8 * count;
        void Entry(uint id)
        {
            U32(table, id);
            U32(table, (uint)(begins + body.Count));
        }
        if (Names.Count > 0)
        {
            Entry(0);
            U32(body, (uint)Names.Count);
            foreach (var (id, name) in Names)
            {
                var bytes = Bytes(name);
                U32(body, id);
                U32(body, (uint)bytes.Length);
                body.AddRange(bytes);
            }
            while (body.Count % 4 != 0)
                body.Add(0);
        }
        Entry(1);
        Value(body, unchecked((short)(plain ? Western : Utf8)), true);
        foreach (var (id, value) in Values)
        {
            Entry(id);
            Value(body, value, true);
        }
        while (body.Count % 4 != 0)
            body.Add(0);
        var all = new List<byte>();
        U32(all, (uint)(begins + body.Count));
        U32(all, (uint)count);
        all.AddRange(table);
        all.AddRange(body);
        return [.. all];
    }

    // ------------------------------------------------------------------------------------------------------------
    // Reading

    /// <summary>The sets of a stream; what is damaged in it is left out.</summary>
    public static List<PropertySet> Read(ReadOnlySpan<byte> stream)
    {
        var sets = new List<PropertySet>();
        if (stream.Length < 28 || BinaryPrimitives.ReadUInt16LittleEndian(stream) != 0xFFFE)
            return sets;
        var count = Math.Min(2, BinaryPrimitives.ReadUInt32LittleEndian(stream[24..]));
        for (var i = 0; i < count && 48 + 20 * i <= stream.Length; i++)
        {
            var place = BinaryPrimitives.ReadUInt32LittleEndian(stream[(44 + 20 * i)..]);
            if (place > stream.Length - 8)
                continue;
            var set = new PropertySet(new Guid(stream.Slice(28 + 20 * i, 16)));
            set.ReadBody(stream[(int)place..]);
            sets.Add(set);
        }
        return sets;
    }

    void ReadBody(ReadOnlySpan<byte> body)
    {
        var count = Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(body[4..]), (uint)(body.Length - 8) / 8);
        var page = Western;
        uint At(ReadOnlySpan<byte> body, uint i, int part) => BinaryPrimitives.ReadUInt32LittleEndian(body[(int)(8 + 8 * i + part)..]);
        for (uint i = 0; i < count; i++)
        {
            // Which code page the texts are in has to be known before them.
            if (At(body, i, 0) == 1 && At(body, i, 4) is var place && place <= body.Length - 6)
                page = BinaryPrimitives.ReadUInt16LittleEndian(body[(int)(place + 4)..]);
        }
        for (uint i = 0; i < count; i++)
        {
            var (id, place) = (At(body, i, 0), At(body, i, 4));
            if (id == 1 || place > body.Length - 4)
                continue;
            var at = (int)place;
            if (id == 0)
                ReadNames(body, at, page);
            else if (ReadValue(body, ref at, page) is { } value)
                Values.Add((id, value));
        }
    }

    static string? Text(ReadOnlySpan<byte> bytes, int page)
    {
        if (page == 1200)
            return Encoding.Unicode.GetString(bytes).TrimEnd('\0');
        var end = bytes.IndexOf((byte)0);
        bytes = end >= 0 ? bytes[..end] : bytes;
        if (page == Utf8)
            return Encoding.UTF8.GetString(bytes);
        return (CodePagesEncodingProvider.Instance.GetEncoding(page) ?? Encoding.Latin1).GetString(bytes);
    }

    void ReadNames(ReadOnlySpan<byte> body, int at, int page)
    {
        var count = BinaryPrimitives.ReadUInt32LittleEndian(body[at..]);
        at += 4;
        for (uint i = 0; i < count && at <= body.Length - 8; i++)
        {
            var id = BinaryPrimitives.ReadUInt32LittleEndian(body[at..]);
            var length = BinaryPrimitives.ReadUInt32LittleEndian(body[(at + 4)..]);
            at += 8;
            var size = page == 1200 ? 2L * length : length;
            if (size > body.Length - at)
                return;
            if (Text(body.Slice(at, (int)size), page) is { } name)
                Names[id] = name;
            at += (int)size;
            if (page == 1200)
                at = (at + 3) & ~3;
        }
    }

    static object? ReadValue(ReadOnlySpan<byte> body, ref int at, int page, int? given = null, int depth = 0)
    {
        if (given == null && at > body.Length - 4)
            return null;
        var type = given ?? (int)BinaryPrimitives.ReadUInt32LittleEndian(body[at..]);
        if (given == null)
            at += 4;
        var rest = body[Math.Min(at, body.Length)..];
        switch (type)
        {
            case I2 when rest.Length >= 2:
                at += 4;
                return (int)BinaryPrimitives.ReadInt16LittleEndian(rest);
            case I4 or UI4 when rest.Length >= 4:
                at += 4;
                return BinaryPrimitives.ReadInt32LittleEndian(rest);
            case R8 when rest.Length >= 8:
                at += 8;
                return BinaryPrimitives.ReadDoubleLittleEndian(rest);
            case Bool when rest.Length >= 2:
                at += 4;
                return BinaryPrimitives.ReadInt16LittleEndian(rest) != 0;
            case FileTime when rest.Length >= 8:
                at += 8;
                var ticks = BinaryPrimitives.ReadInt64LittleEndian(rest);
                return ticks > 0 && ticks < DateTime.MaxValue.Ticks - 504_911_232_000_000_000 ? DateTime.FromFileTimeUtc(ticks) : null;
            case Ansi or Wide or Blob when rest.Length >= 4:
                var length = BinaryPrimitives.ReadUInt32LittleEndian(rest);
                var size = type == Wide ? 2L * length : length;
                if (size > rest.Length - 4)
                    return null;
                at += 4 + (int)size;
                var bytes = rest.Slice(4, (int)size);
                return type == Blob ? bytes.ToArray() : Text(bytes, type == Wide ? 1200 : page);
            case Vector | Ansi or Vector | Wide or Vector | Variants when rest.Length >= 4 && depth == 0:
                var count = BinaryPrimitives.ReadUInt32LittleEndian(rest);
                at += 4;
                var list = new List<object>();
                for (uint i = 0; i < count; i++)
                {
                    if (ReadValue(body, ref at, page, type == (Vector | Variants) ? null : type & 0xFFF, 1) is not { } one)
                        return null;
                    list.Add(one);
                }
                return type == (Vector | Variants) ? list.ToArray() : list.Cast<string>().ToArray();
            default:
                return null;
        }
    }
}
