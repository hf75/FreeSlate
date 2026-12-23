using System.Buffers.Binary;
using System.Text;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba.Forms;

/// <summary>How a structure of [MS-OFORMS] keeps one of its values.</summary>
enum FormType : byte
{
    /// <summary>That it is there says it all.</summary>
    Flag,
    Byte,
    Word,
    Long,
    Text,

    /// <summary>One text for each tab.</summary>
    Texts,

    /// <summary>A size or a place.</summary>
    Pair,

    /// <summary>A picture or a font, which stands behind the structure.</summary>
    Thing,
}

/// <summary>One value of a structure.</summary>
/// <param name="Bit">The bit of the structure's mask that says whether it is there.</param>
/// <param name="Name">What the specification calls it.</param>
/// <param name="Default">What a number is where it is not there; numbers less than zero as the file has them.</param>
/// <param name="Second">The second number of a pair where it is not there.</param>
readonly record struct FormField(int Bit, string Name, FormType Type, long Default = 0, int Second = 0);

/// <summary>The values a kind of structure has, in the order of their bits.</summary>
sealed class FormLayout(int version, params FormField[] fields)
{
    /// <summary>The first two bytes of the structure.</summary>
    public int Version => version;

    public ReadOnlySpan<FormField> Fields => fields;

    /// <summary>Whether its mask has 64 bits.</summary>
    public bool Wide { get; } = fields[^1].Bit > 31;

    public int Find(string name) => Array.FindIndex(fields, f => f.Name == name);

    public int this[string name] => Find(name) is >= 0 and var at ? at : throw new InvalidOperationException($"No structure's value is called {name}.");
}

/// <summary>
/// A structure of a dialog's storage ([MS-OFORMS] 2.1.1.2): a mask that says which values are there, the small ones, the large ones, and behind it
/// pictures and fonts. Values that are the default are not stored. One that nobody changed is written as it was read.
/// </summary>
sealed class FormRecord(FormLayout layout)
{
    static readonly Guid PictureClass = new("0BE35204-8F91-11CE-9DE3-00AA004BB851"), FontClass = new("0BE35203-8F91-11CE-9DE3-00AA004BB851"), TextClass = new("AFC20920-DA4E-11CE-B943-00AA006887B4");

    /// <summary>The first number of a picture.</summary>
    const uint Preamble = 0x0000746C;

    /// <summary>Numbers as long, texts, pairs, the bytes of a picture or a font; null for the default.</summary>
    readonly object?[] values = new object?[layout.Fields.Length];

    /// <summary>Bits of the mask the specification says nothing about, and bytes behind the values it tells of.</summary>
    ulong others;

    byte[] behind = [];

    /// <summary>What it was read from; null for one made anew or changed.</summary>
    byte[]? source;

    public FormLayout Layout => layout;

    /// <summary>The value itself where it is there.</summary>
    public object? this[string name]
    {
        get => values[layout[name]];
        set
        {
            var at = layout[name];
            var field = layout.Fields[at];
            // What is the default is not stored.
            if (value is long number && number == field.Default || value is "" || value is (int x, int y) && (x, y) == ((int)field.Default, field.Second) || value is false)
                value = null;
            if (Same(values[at], value))
                return;
            values[at] = value;
            source = null;
        }
    }

    /// <summary>Whether two values are the same.</summary>
    public static bool Same(object? a, object? b) => a is byte[] first && b is byte[] second ? first.AsSpan().SequenceEqual(second) : a is string[] many && b is string[] others ? many.AsSpan().SequenceEqual(others) : Equals(a, b);

    public bool Has(string name) => layout.Find(name) >= 0;

    public long Number(string name) => this[name] is long number ? number : layout.Fields[layout[name]].Default;

    public string Text(string name) => this[name] as string ?? "";

    public (int X, int Y) Pair(string name) => this[name] is (int x, int y) ? (x, y) : ((int)layout.Fields[layout[name]].Default, layout.Fields[layout[name]].Second);

    public bool Bit(string name, int bit) => (Number(name) >> bit & 1) != 0;

    public void Set(string name, int bit, bool on) => this[name] = on ? Number(name) | 1L << bit : Number(name) & ~(1L << bit);

    /// <summary>Reads the structure and the pictures and fonts behind it.</summary>
    public static FormRecord Read(FormLayout layout, VbaBytes input)
    {
        var start = input.At;
        var record = new FormRecord(layout);
        if (input.Word() != layout.Version)
            throw new InvalidDataException("A structure of a dialog is of another version.");
        var body = input.Next(input.Word()).ToArray();
        var data = new VbaBytes(body);
        var mask = layout.Wide ? data.Long() | (ulong)data.Long() << 32 : data.Long();
        // The numbers first, and of the texts how long they are.
        var lengths = new uint[record.values.Length];
        for (var i = 0; i < record.values.Length; i++)
        {
            var field = layout.Fields[i];
            if ((mask >> field.Bit & 1) == 0)
                continue;
            mask &= ~(1UL << field.Bit);
            switch (field.Type)
            {
                case FormType.Flag:
                    record.values[i] = true;
                    break;
                case FormType.Byte:
                    record.values[i] = (long)data.Next(1)[0];
                    break;
                case FormType.Word:
                    data.Align(2);
                    record.values[i] = (long)data.Word();
                    break;
                case FormType.Long:
                    data.Align(4);
                    record.values[i] = (long)data.Long();
                    break;
                case FormType.Thing:
                    data.Align(2);
                    data.Next(2);
                    record.values[i] = Array.Empty<byte>();
                    break;
                case FormType.Text or FormType.Texts:
                    data.Align(4);
                    lengths[i] = data.Long();
                    record.values[i] = "";
                    break;
                default:
                    record.values[i] = (0, 0);
                    break;
            }
        }
        record.others = mask;
        data.Align(4);
        for (var i = 0; i < record.values.Length; i++)
        {
            if (record.values[i] == null)
                continue;
            switch (layout.Fields[i].Type)
            {
                case FormType.Pair:
                    record.values[i] = ((int)data.Long(), (int)data.Long());
                    break;
                case FormType.Text:
                    record.values[i] = One(data, lengths[i], lengths[i] >> 31 == 1 ? 1 : 2);
                    break;
                case FormType.Texts:
                    var items = new VbaBytes(data.Next(lengths[i]).ToArray());
                    var texts = new List<string>();
                    while (items.Left > 0)
                    {
                        var length = items.Long();
                        // Here the number is one of characters, not of bytes.
                        texts.Add(One(items, length >> 31 == 1 ? length : Math.Min(length, int.MaxValue / 2) * 2, length >> 31 == 1 ? 1 : 2));
                    }
                    record.values[i] = texts.ToArray();
                    break;
            }
        }
        record.behind = data.Rest().ToArray();
        for (var i = 0; i < record.values.Length; i++)
        {
            if (layout.Fields[i].Type == FormType.Thing && record.values[i] != null)
                record.values[i] = Thing(input);
        }
        record.source = input.From(start);
        return record;

        static string One(VbaBytes data, uint length, int width)
        {
            var bytes = data.Next(length & int.MaxValue);
            var text = width == 1 ? Encoding.Latin1.GetString(bytes) : Encoding.Unicode.GetString(bytes[..(bytes.Length & ~1)]);
            data.Align(4);
            return text;
        }
    }

    /// <summary>A picture or a font with the class before it that says which it is.</summary>
    static byte[] Thing(VbaBytes input)
    {
        var start = input.At;
        var id = input.Guid();
        if (id == PictureClass)
        {
            if (input.Long() != Preamble)
                throw new InvalidDataException("A picture of a dialog is damaged.");
            input.Counted();
        }
        else if (id == FontClass)
        {
            input.Next(10);
            input.Next(input.Next(1)[0]);
        }
        else if (id == TextClass)
            Read(FormLayouts.TextLook, input);
        else
            throw new InvalidDataException("A dialog has a picture or font of a kind nobody knows.");
        return input.From(start);
    }

    public byte[] ToArray() => source ?? Build();

    /// <summary>The structure put together from its values, also where nobody changed it.</summary>
    public byte[] Build()
    {
        var (data, extra, things) = (new VbaRecords(), new VbaRecords(), new VbaRecords());
        var mask = others;
        for (var i = 0; i < values.Length; i++)
        {
            var field = layout.Fields[i];
            if (values[i] is not { } value)
                continue;
            mask |= 1UL << field.Bit;
            switch (field.Type)
            {
                case FormType.Byte:
                    data.Bytes([(byte)(long)value]);
                    break;
                case FormType.Word:
                    data.Align(2);
                    data.Word((ushort)(long)value);
                    break;
                case FormType.Long:
                    data.Align(4);
                    data.Long((uint)(long)value);
                    break;
                case FormType.Thing:
                    data.Align(2);
                    data.Word(0xFFFF);
                    things.Bytes((byte[])value);
                    break;
                case FormType.Pair:
                    var (x, y) = ((int, int))value;
                    extra.Long((uint)x);
                    extra.Long((uint)y);
                    break;
                case FormType.Text:
                    data.Align(4);
                    var (bytes, narrow) = One((string)value);
                    data.Long((uint)bytes.Length | (narrow ? 0x80000000 : 0));
                    extra.Bytes(bytes);
                    extra.Align(4);
                    break;
                case FormType.Texts:
                    data.Align(4);
                    var texts = new VbaRecords();
                    foreach (var text in (string[])value)
                    {
                        (bytes, narrow) = One(text);
                        texts.Long((uint)text.Length | (narrow ? 0x80000000 : 0));
                        texts.Bytes(bytes);
                        texts.Align(4);
                    }
                    var all = texts.ToArray();
                    data.Long((uint)all.Length);
                    extra.Bytes(all);
                    break;
            }
        }
        data.Align(4);
        var (small, large) = (data.ToArray(), extra.ToArray());
        var size = (layout.Wide ? 8 : 4) + small.Length + large.Length + behind.Length;
        if (size > ushort.MaxValue)
            throw new InvalidOperationException("A control has longer texts than its file can hold.");
        var output = new VbaRecords();
        output.Word(layout.Version);
        output.Word(size);
        output.Long((uint)mask);
        if (layout.Wide)
            output.Long((uint)(mask >> 32));
        output.Bytes(small);
        output.Bytes(large);
        output.Bytes(behind);
        output.Bytes(things.ToArray());
        return output.ToArray();

        // Texts whose signs all fit a byte are stored in bytes.
        static (byte[] Bytes, bool Narrow) One(string text) =>
            text.Length > 0 && !text.AsSpan().ContainsAnyExceptInRange('\0', '\u00FF') ? (Encoding.Latin1.GetBytes(text), true) : (Encoding.Unicode.GetBytes(text), false);
    }

    public FormRecord Clone()
    {
        var copy = new FormRecord(layout) { others = others, behind = behind, source = source };
        values.CopyTo(copy.values, 0);
        return copy;
    }

    // ---------------------------------------------------------------- pictures and fonts

    /// <summary>The bytes of a picture's file: a bitmap, GIF, JPEG, metafile or icon; null for none.</summary>
    public byte[]? Picture(string name) => this[name] is byte[] { Length: > 24 } thing && new Guid(thing.AsSpan(0, 16)) == PictureClass ? thing[24..] : null;

    public void SetPicture(string name, byte[]? file)
    {
        if (file is not { Length: > 0 })
        {
            this[name] = null;
            return;
        }
        var output = new VbaRecords();
        output.Bytes(PictureClass.ToByteArray());
        output.Long(Preamble);
        output.Counted(file);
        this[name] = output.ToArray();
    }

    /// <summary>The font of a form, whose name is in the code page of the project; null where it has none of its own.</summary>
    public VbaControlFont? Font(string name, Encoding encoding)
    {
        if (this[name] is not byte[] { Length: > 16 } thing)
            return null;
        var input = new VbaBytes(thing);
        if (input.Guid() == TextClass)
            return VbaControlFont.Of(Read(FormLayouts.TextLook, input));
        var head = input.Next(10);
        var (charset, flags, weight, height) = (BinaryPrimitives.ReadInt16LittleEndian(head[1..]), head[3], BinaryPrimitives.ReadInt16LittleEndian(head[4..]), BinaryPrimitives.ReadUInt32LittleEndian(head[6..]));
        var face = encoding.GetString(input.Next(input.Next(1)[0]));
        return new VbaControlFont(face, height / 10000.0) { Weight = weight == 0 ? 400 : weight, Italic = (flags & 2) != 0, Underline = (flags & 4) != 0, Strikethrough = (flags & 8) != 0, Charset = charset };
    }

    public void SetFont(string name, VbaControlFont? font, Encoding encoding)
    {
        if (font == null)
        {
            this[name] = null;
            return;
        }
        var face = encoding.GetBytes(font.Name.Length > 31 ? font.Name[..31] : font.Name);
        var output = new VbaRecords();
        output.Bytes(FontClass.ToByteArray());
        output.Bytes([1]);
        output.Word(font.Charset);
        output.Bytes([(byte)((font.Italic ? 2 : 0) | (font.Underline ? 4 : 0) | (font.Strikethrough ? 8 : 0))]);
        output.Word(font.Weight);
        output.Long((uint)Math.Round(font.Size * 10000));
        output.Bytes([(byte)face.Length]);
        output.Bytes(face);
        this[name] = output.ToArray();
    }
}
