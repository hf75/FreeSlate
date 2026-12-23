using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The properties of the ActiveX controls of Microsoft Forms, as a workbook keeps them: by name in the part of the control,
/// or in a binary one beside it ([MS-OFORMS] 2.2), which has a bit for each property that is not what it is without
/// saying so, then the values of those in their order, each at a multiple of its size, and at last the texts. Either way
/// they come out of here by the names the format gives them (2.5), numbers as decimals.
/// </summary>
static class FormsProperties
{
    /// <summary>A property whose value is a number of so many bytes, 0 where the bit alone says it, or a text (Text) whose length stands there.</summary>
    readonly record struct Field(int Bit, string Name, int Size, bool Text = false);

    static readonly Field[] Common = [new(0, "ForeColor", 4), new(1, "BackColor", 4), new(2, "VariousPropertyBits", 4)];

    static readonly Field[] CommandButton =
        [.. Common, new(3, "Caption", 4, true), new(4, "PicturePosition", 4), new(6, "MousePointer", 1), new(7, "Picture", 2), new(8, "Accelerator", 2), new(9, "TakeFocusOnClick", 0), new(10, "MouseIcon", 2)];

    static readonly Field[] Label =
        [.. Common, new(3, "Caption", 4, true), new(4, "PicturePosition", 4), new(6, "MousePointer", 1), new(7, "BorderColor", 4), new(8, "BorderStyle", 2), new(9, "SpecialEffect", 2), new(10, "Picture", 2), new(11, "Accelerator", 2), new(12, "MouseIcon", 2)];

    static readonly Field[] ScrollBar =
    [
        .. Common, new(4, "MousePointer", 1), new(5, "Min", 4), new(6, "Max", 4), new(7, "Position", 4), new(9, "PrevEnabled", 4), new(10, "NextEnabled", 4), new(11, "SmallChange", 4), new(12, "LargeChange", 4),
        new(13, "Orientation", 4), new(14, "ProportionalThumb", 2), new(15, "Delay", 4), new(16, "MouseIcon", 2),
    ];

    static readonly Field[] SpinButton =
    [
        .. Common, new(5, "Min", 4), new(6, "Max", 4), new(7, "Position", 4), new(8, "PrevEnabled", 4), new(9, "NextEnabled", 4), new(10, "SmallChange", 4), new(11, "Orientation", 4), new(12, "Delay", 4),
        new(13, "MouseIcon", 2), new(14, "MousePointer", 1),
    ];

    /// <summary>The six controls that share one form: text boxes, lists and buttons that are on or off.</summary>
    static readonly Field[] Morph =
    [
        new(0, "VariousPropertyBits", 4), new(1, "BackColor", 4), new(2, "ForeColor", 4), new(3, "MaxLength", 4), new(4, "BorderStyle", 1), new(5, "ScrollBars", 1), new(6, "DisplayStyle", 1), new(7, "MousePointer", 1),
        new(9, "PasswordChar", 2), new(10, "ListWidth", 4), new(11, "BoundColumn", 2), new(12, "TextColumn", 2), new(13, "ColumnCount", 2), new(14, "ListRows", 2), new(15, "cColumnInfo", 2), new(16, "MatchEntry", 1),
        new(17, "ListStyle", 1), new(18, "ShowDropButtonWhen", 1), new(20, "DropButtonStyle", 1), new(21, "MultiSelect", 1), new(22, "Value", 4, true), new(23, "Caption", 4, true), new(24, "PicturePosition", 4),
        new(25, "BorderColor", 4), new(26, "SpecialEffect", 4), new(27, "MouseIcon", 2), new(28, "Picture", 2), new(29, "Accelerator", 2), new(32, "GroupName", 4, true),
    ];

    /// <summary>The controls by the class ids Windows knows them by, with the end of the ids of their programs (Forms.CheckBox.1).</summary>
    static readonly (string Class, ActiveXKind Kind, Field[]? Fields)[] Classes =
    [
        ("D7053240-CE69-11CD-A777-00DD01143C57", ActiveXKind.CommandButton, CommandButton), ("978C9E23-D4B0-11CE-BF2D-00AA003F40D0", ActiveXKind.Label, Label),
        ("8BD21D10-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.TextBox, Morph), ("8BD21D20-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.ListBox, Morph), ("8BD21D30-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.ComboBox, Morph),
        ("8BD21D40-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.CheckBox, Morph), ("8BD21D50-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.OptionButton, Morph), ("8BD21D60-EC42-11CE-9E0D-00AA006002F3", ActiveXKind.ToggleButton, Morph),
        ("DFD181E0-5E2F-11CE-A449-00AA004A803D", ActiveXKind.ScrollBar, ScrollBar), ("79176FB0-B7F2-11CE-97EF-00AA006D2776", ActiveXKind.SpinButton, SpinButton),
        ("4C599241-6926-101B-9992-00000B65C6F9", ActiveXKind.Image, null), ("6E182020-F460-11CE-9BCD-00AA00608E01", ActiveXKind.Frame, null),
    ];

    static (string Class, ActiveXKind Kind, Field[]? Fields) Of(Guid type) => Array.Find(Classes, c => new Guid(c.Class) == type);

    /// <summary>What a control is by its class.</summary>
    public static ActiveXKind KindOf(Guid type) => Of(type).Kind;

    /// <summary>The class of a control and its properties by their names; no properties where they are kept in another form.</summary>
    public static (Guid Class, Dictionary<string, string> Values) Read(Workbook book, string part)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        if (book.Parts.Read(part).Root is not { } root || !Guid.TryParse((string?)Named(root, "classid"), out var type))
            return (Guid.Empty, values);
        foreach (var property in root.Elements().Where(e => e.Name.LocalName == "ocxPr"))
        {
            if ((string?)Named(property, "name") is { } name && (string?)Named(property, "value") is { } value)
                values[name] = value;
        }
        if ((string?)Named(root, "id") is { } id && book.Package.Relationship(part, id) is { External: false } link && book.Package.Exists(link.Target) && Of(type).Fields is { } fields)
        {
            var bytes = book.Package.ReadBytes(link.Target, keep: true);
            // The class once more, then the control.
            if (bytes.Length > 16 && new Guid(bytes.AsSpan(0, 16)) == type)
                Read(bytes.AsSpan(16), fields, values);
        }
        return (type, values);
    }

    static XAttribute? Named(XElement element, string name) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == name);

    static void Read(ReadOnlySpan<byte> data, Field[] fields, Dictionary<string, string> values)
    {
        var wide = ReferenceEquals(fields, Morph);
        var at = wide ? 12 : 8;
        // The version is 0 and 2 for all of them; how many bytes there are counts from behind that count.
        if (data.Length < at || data[0] != 0 || data[1] != 2)
            return;
        data = data[..Math.Min(data.Length, 4 + BinaryPrimitives.ReadUInt16LittleEndian(data[2..]))];
        if (data.Length < at)
            return;
        var mask = wide ? BinaryPrimitives.ReadUInt64LittleEndian(data[4..]) : BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
        var texts = new List<(string Name, uint Length)>();
        foreach (var (bit, name, size, text) in fields)
        {
            if ((mask >> bit & 1) == 0)
                continue;
            if (size == 0)
            {
                // Its bit says that it is not what it is without saying so, which is yes.
                values[name] = "0";
                continue;
            }
            at = (at + size - 1) / size * size;
            if (at + size > data.Length)
                return;
            var number = size switch { 1 => data[at], 2 => BinaryPrimitives.ReadUInt16LittleEndian(data[at..]), _ => BinaryPrimitives.ReadUInt32LittleEndian(data[at..]) };
            at += size;
            if (text)
                texts.Add((name, number));
            else
                values[name] = number.ToString(CultureInfo.InvariantCulture);
        }
        at = (at + 3) / 4 * 4;
        // The size stands before the texts of the six that share a form, behind that of the others.
        var sized = wide ? (mask >> 8 & 1) != 0 : (mask >> (ReferenceEquals(fields, ScrollBar) || ReferenceEquals(fields, SpinButton) ? 3 : 5) & 1) != 0;
        if (wide && sized)
            Size(data);
        foreach (var (name, said) in texts)
        {
            // The highest bit says that each character is a byte, which is the lower one of its two.
            var length = (int)(said & 0x7FFFFFFF);
            if (at + (long)length > data.Length)
                return;
            values[name] = (said >> 31 != 0 ? Encoding.Latin1 : Encoding.Unicode).GetString(data.Slice(at, length));
            at = (at + length + 3) / 4 * 4;
        }
        if (!wide && sized)
            Size(data);

        void Size(ReadOnlySpan<byte> data)
        {
            if (at + 8 <= data.Length)
                values["Size"] = string.Create(CultureInfo.InvariantCulture, $"{BinaryPrimitives.ReadInt32LittleEndian(data[at..])};{BinaryPrimitives.ReadInt32LittleEndian(data[(at + 4)..])}");
            at += 8;
        }
    }
}
