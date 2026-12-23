using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The fields of a record and the attributes of the element it stands for. A record is described once, by the calls
/// that name its fields in their order: run over a record they write the element's attributes, run over an element they
/// write the record's data. A field without a name is one the format reserves. An attribute with its default value is
/// not written, as Excel does, and one that is missing gives the default; null for a default says that the attribute
/// is always written.
/// </summary>
sealed partial class Exchange
{
    // Writing records: from an element.
    readonly RecordWriter? records;

    // Reading records: into markup.
    readonly byte[] data = [];
    readonly Markup? markup;
    int at;
    readonly int end;

    /// <summary>Elements a field stands for, written when the attributes are.</summary>
    List<Action<Markup>>? later;

    /// <summary>Writes the record's data from the element's attributes.</summary>
    public Exchange(RecordWriter records, XElement element, ExchangeContext context) =>
        (this.records, Element, Context) = (records, element, context);

    /// <summary>Reads the record's data into the attributes of the element that is open.</summary>
    public Exchange(byte[] data, int start, int length, Markup markup, ExchangeContext context) =>
        (this.data, at, end, this.markup, Element, Context) = (data, start, start + length, markup, Nothing, context);

    static readonly XElement Nothing = new("none");

    /// <summary>What the part's formulas and texts refer to.</summary>
    public ExchangeContext Context { get; }

    /// <summary>Whether an element is written as a record; else a record is read.</summary>
    public bool Writes => records != null;

    /// <summary>What reads the records: for what a record needs of those behind it.</summary>
    public RecordReader? Reader { get; init; }

    /// <summary>The element that is written; an empty one when a record is read.</summary>
    public XElement Element { get; private set; }

    /// <summary>The markup a record is read into.</summary>
    public Markup Markup => markup!;

    public RecordWriter Records => records!;

    /// <summary>How many bytes of the record are not read yet.</summary>
    public int Left => end - at;

    /// <summary>Whether there is more to a field: always when writing, when reading only as long as the record has it.</summary>
    public bool More(int size = 1) => Writes || Left >= size;

    /// <summary>The mark that stood before the record that is read, until it is written as an attribute.</summary>
    public string? Uid { get; init; }

    bool marked;

    /// <summary>Writes the mark of the element that is read, where it has one, as the next of its attributes; without a call it is the last.</summary>
    public void Marked(string attribute)
    {
        if (!marked && Uid != null)
            markup!.Attr(attribute, Uid);
        marked = true;
    }

    /// <summary>What a record that only newer versions read says of the element that is read; null where there was none before it.</summary>
    public Exchange? Aside(int type)
    {
        foreach (var (aside, bytes) in Context.Asides)
        {
            if (aside == type)
                return new Exchange(bytes, 0, bytes.Length, markup!, Context);
        }
        return null;
    }

    /// <summary>Puts an element off until the attributes of the one that is open are written.</summary>
    public void Later(Action<Markup> element) => (later ??= []).Add(element);

    /// <summary>Writes the elements that were put off.</summary>
    public void Finish()
    {
        if (later == null)
            return;
        foreach (var element in later)
            element(markup!);
        later = null;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Attributes

    /// <summary>The namespaces of the prefixes the descriptions use.</summary>
    static readonly Dictionary<string, XNamespace> prefixes = new(StringComparer.Ordinal)
    {
        ["r"] = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ["xr"] = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
        ["xr2"] = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2",
        ["xr3"] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3",
        ["xr6"] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6",
        ["xr9"] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9",
        ["xr10"] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
        ["xr16"] = "http://schemas.microsoft.com/office/spreadsheetml/2017/revision16",
        ["x14"] = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        ["x14ac"] = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
        ["x15"] = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main",
        ["x15ac"] = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac",
        ["x16"] = "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main",
        ["x16r2"] = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main",
        ["x16r3"] = "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main",
        ["xda"] = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray",
        ["xlrd"] = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata",
        ["xlrd2"] = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2",
        ["xcalcf"] = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures",
        ["xlwcv"] = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion",
        ["xpdl"] = "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout",
        ["xxl21"] = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021",
        ["xxlnp"] = "http://schemas.microsoft.com/office/spreadsheetml/2019/extlinksprops",
        ["xlecs"] = "http://schemas.microsoft.com/office/spreadsheetml/2023/externalCodeService",
        ["xxpvi"] = "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo",
        ["xlpdsc"] = "http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean",
        ["xlsdti"] = "http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons",
        ["x"] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        ["xm"] = "http://schemas.microsoft.com/office/excel/2006/main",
        ["mc"] = "http://schemas.openxmlformats.org/markup-compatibility/2006",
        // Only in the alternatives of strict files, which refer to the old drawings in no other way: <mc:Choice Requires="v">
        // holds the legacyDrawing of a sheet, and without it Excel refuses a binary workbook with notes (measured).
        ["v"] = "urn:schemas-microsoft-com:vml",
        ["xml"] = XNamespace.Xml,
    };

    const string StrictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    /// <summary>The namespace a prefix of the descriptions stands for.</summary>
    public static string Namespace(string prefix) => prefixes[prefix].NamespaceName;

    /// <summary>An attribute's name in full: "r:id" with the namespace of relationships.</summary>
    public static XName Name(string attribute) => attribute.IndexOf(':') is > 0 and var colon ? prefixes[attribute[..colon]] + attribute[(colon + 1)..] : attribute;

    /// <summary>An attribute of the element that is written, as it stands there.</summary>
    public string? Attribute(string name) => Attribute(Element, name);

    public static string? Attribute(XElement element, string name) =>
        (string?)element.Attribute(Name(name)) ?? (name.StartsWith("r:", StringComparison.Ordinal) ? (string?)element.Attribute(XName.Get(name[2..], StrictRelationships)) : null);

    /// <summary>A child of the element that is written, by its name without a prefix.</summary>
    public XElement? Child(string name) => Children(Element).FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>
    /// The children of an element as this version of Excel reads them: of the choices markup gives for several versions
    /// (mc:AlternateContent) the first whose namespaces are known, else the one for all others.
    /// </summary>
    public static IEnumerable<XElement> Children(XElement element)
    {
        foreach (var child in element.Elements())
        {
            if (child.Name.LocalName != "AlternateContent" || child.Name.Namespace != prefixes["mc"])
            {
                yield return child;
                continue;
            }
            var chosen = child.Elements().FirstOrDefault(c => c.Name.LocalName == "Choice" && ((string?)c.Attribute("Requires") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries)
                    .All(prefix => c.GetNamespaceOfPrefix(prefix) is { } space && prefixes.ContainsValue(space)))
                ?? child.Elements().FirstOrDefault(c => c.Name.LocalName == "Fallback");
            if (chosen == null)
                continue;
            foreach (var inner in Children(chosen))
                yield return inner;
        }
    }

    /// <summary>Goes on with another element, a child of the one that is written.</summary>
    public void Turn(XElement? element) => Element = element ?? Nothing;

    /// <summary>The number an attribute's text says.</summary>
    public static double Number(string attribute, string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value
        : throw new InvalidDataException($"The value {text} of {attribute} cannot be read.");

    /// <summary>The whole number an attribute says.</summary>
    public long Whole(string? attribute, long otherwise = 0)
    {
        if (attribute == null || Attribute(attribute) is not { Length: > 0 } text)
            return otherwise;
        return long.TryParse(text.AsSpan().Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var value)
            ? value : (long)Math.Clamp(Number(attribute, text), int.MinValue, uint.MaxValue);
    }

    /// <summary>Whether an attribute's text says yes.</summary>
    public static bool Truth(string text) => text is "1" or "true" or "on" or "t";

    public bool Truth(string attribute, bool otherwise) => Attribute(attribute) is { } text ? Truth(text) : otherwise;

    // ----------------------------------------------------------------------------------------------------------------
    // Fields

    ReadOnlySpan<byte> Take(int size)
    {
        if (size < 0 || size > end - at)
            throw new InvalidDataException("A record is cut short.");
        at += size;
        return data.AsSpan(at - size, size);
    }

    long Field(string? attribute, int size, long? otherwise, bool signed)
    {
        if (records != null)
        {
            var value = Whole(attribute, otherwise ?? 0);
            switch (size)
            {
                case 1:
                    records.U8((int)value);
                    break;
                case 2:
                    records.U16((int)value);
                    break;
                default:
                    records.U32((uint)value);
                    break;
            }
            return value;
        }
        var bytes = Take(size);
        long read = size switch
        {
            1 => bytes[0],
            2 => signed ? BinaryPrimitives.ReadInt16LittleEndian(bytes) : BinaryPrimitives.ReadUInt16LittleEndian(bytes),
            _ => signed ? BinaryPrimitives.ReadInt32LittleEndian(bytes) : BinaryPrimitives.ReadUInt32LittleEndian(bytes),
        };
        if (attribute != null && read != otherwise)
            markup!.Attr(attribute, read);
        return read;
    }

    /// <summary>A whole number in four bytes; the attribute is left out where it has the given value.</summary>
    public int I32(string? attribute, int? otherwise = 0) => (int)Field(attribute, 4, otherwise, true);

    public uint U32(string? attribute, uint? otherwise = 0) => (uint)Field(attribute, 4, otherwise, false);

    public int I16(string? attribute, int? otherwise = 0) => (int)Field(attribute, 2, otherwise, true);

    public int U16(string? attribute, int? otherwise = 0) => (int)Field(attribute, 2, otherwise, false);

    public int U8(string? attribute, int? otherwise = 0) => (int)Field(attribute, 1, otherwise, false);

    public double F64(string? attribute, double? otherwise = 0)
    {
        if (records != null)
        {
            var value = attribute != null && Attribute(attribute) is { Length: > 0 } text ? Number(attribute, text) : otherwise ?? 0;
            records.F64(value);
            return value;
        }
        var read = BinaryPrimitives.ReadDoubleLittleEndian(Take(8));
        if (attribute != null && read != otherwise)
            markup!.Attr(attribute, read);
        return read;
    }

    /// <summary>A margin of a page in inches, which markup always has.</summary>
    public void Margin(string attribute, double otherwise)
    {
        if (records != null)
            F64(attribute, otherwise);
        else
            markup!.Attr(attribute, Markup.Margin(F64(null)));
    }

    /// <summary>A truth in four bytes.</summary>
    public bool Bool32(string? attribute, bool? otherwise = false, bool opposite = false)
    {
        if (records != null)
        {
            var value = attribute != null && Attribute(attribute) is { } text ? Truth(text) : otherwise ?? false;
            records.I32(value != opposite ? 1 : 0);
            return value;
        }
        var read = BinaryPrimitives.ReadInt32LittleEndian(Take(4)) != 0 != opposite;
        if (attribute != null && read != otherwise)
            markup!.Attr(attribute, read ? "1" : "0");
        return read;
    }

    /// <summary>How many children of a name the element has, in four bytes; the attribute count says it in markup, always or where it is not the given number.</summary>
    public int Count(string child, string? attribute = "count", int? otherwise = null)
    {
        if (records != null)
        {
            var count = Children(Element).Count(e => e.Name.LocalName == child);
            records.I32(count);
            return count;
        }
        return I32(attribute, otherwise);
    }

    /// <summary>A text; the attribute is left out where it is the given one.</summary>
    public string Text(string? attribute, string? otherwise = null)
    {
        if (records != null)
        {
            var value = (attribute == null ? null : Attribute(attribute)) is { } text ? XString.Decode(text) : otherwise ?? "";
            records.Text(value);
            return value;
        }
        var count = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        if (count > (uint)Left / 2)
            throw new InvalidDataException("A record is cut short.");
        var read = Wide.Read(Take((int)count * 2));
        if (attribute != null && read != otherwise)
            markup!.Escaped(attribute, read);
        return read;
    }

    /// <summary>A text that may be none, whose attribute is missing then.</summary>
    public string? NullableText(string? attribute)
    {
        if (records != null)
        {
            var value = (attribute == null ? null : Attribute(attribute)) is { } text ? XString.Decode(text) : null;
            records.NullableText(value);
            return value;
        }
        if (Left >= 4 && BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at)) == uint.MaxValue)
        {
            at += 4;
            return null;
        }
        return Text(attribute);
    }

    /// <summary>A text that is in the record only where a flag before it says so.</summary>
    public string? Text(bool there, string attribute) => there ? Text(attribute) : null;

    /// <summary>Bytes the format reserves or that say nothing: zeros when written.</summary>
    public void Skip(int size)
    {
        if (records != null)
            records.Zeros(size);
        else
            Take(size);
    }

    /// <summary>Bytes of the record that is read.</summary>
    public ReadOnlySpan<byte> Bytes(int size) => Take(size);

    /// <summary>An identifier of sixteen bytes, in braces in the attribute.</summary>
    /// <param name="attribute">The attribute.</param>
    /// <param name="always">Writes it also where it is all zeros.</param>
    public void Guid(string attribute, bool always = false)
    {
        if (records != null)
        {
            Span<byte> bytes = stackalloc byte[16];
            if (!System.Guid.TryParse(Attribute(attribute), out var guid) || !guid.TryWriteBytes(bytes))
                bytes.Clear();
            records.Bytes(bytes);
            return;
        }
        var read = new Guid(Take(16));
        if (always || read != System.Guid.Empty)
            markup!.Attr(attribute, read.ToString("B").ToUpperInvariant());
    }

    /// <summary>The hash of an old password in two bytes, in four hexadecimal digits in the attribute; none is zero.</summary>
    public int Password(string attribute)
    {
        if (records != null)
        {
            var given = ushort.TryParse(Attribute(attribute), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var hash) ? hash : 0;
            records.U16(given);
            return given;
        }
        var read = BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
        if (read != 0)
            markup!.Attr(attribute, read.ToString("X4", CultureInfo.InvariantCulture));
        return read;
    }

    /// <summary>The newer hash of a password, the salt it was made with and the algorithm's name; nothing of them where there is no password.</summary>
    public void Hash(string algorithm, string hash, string salt)
    {
        if (records != null)
        {
            var (h, s) = (Binary(hash), Binary(salt));
            records.I32(h.Length).Bytes(h).I32(s.Length).Bytes(s);
            NullableText(algorithm);
            return;
        }
        var made = Take(I32(null)).ToArray();
        var salted = Take(I32(null)).ToArray();
        if (NullableText(algorithm) != null || made.Length > 0)
            markup!.Attr(hash, Convert.ToBase64String(made)).Attr(salt, Convert.ToBase64String(salted));
    }

    byte[] Binary(string attribute)
    {
        try
        {
            return Attribute(attribute) is { } text ? Convert.FromBase64String(text) : [];
        }
        catch (FormatException)
        {
            return [];
        }
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Flags

    /// <summary>What some bits of a field say.</summary>
    /// <param name="Name">The attribute; null for bits the format reserves.</param>
    /// <param name="Size">How many bits.</param>
    /// <param name="Otherwise">What a missing attribute stands for; -1 where it is always written.</param>
    /// <param name="Opposite">The bit says the opposite of the attribute.</param>
    /// <param name="Values">The attribute's values by their numbers; null for a flag or a number.</param>
    /// <param name="There">The bit says whether the attribute is there at all: its value follows in the record.</param>
    readonly record struct Said(string? Name, int Size, long Otherwise, bool Opposite, string[]? Values, bool There = false);

    static readonly ConcurrentDictionary<string, Said[]> described = new(StringComparer.Ordinal);

    static Said[] Describe(string fields)
    {
        var bits = new List<Said>();
        foreach (var field in fields.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (field[0] is '-' or '+')
            {
                var size = field.Length > 1 ? int.Parse(field.AsSpan(1), NumberStyles.None, CultureInfo.InvariantCulture) : 1;
                bits.Add(new Said(null, size, field[0] == '+' ? (1L << size) - 1 : 0, false, null));
                continue;
            }
            var opposite = field[0] == '^';
            if (field[opposite ? 1 : 0] == '?')
            {
                bits.Add(new Said(field[(opposite ? 2 : 1)..], 1, 0, opposite, null, There: true));
                continue;
            }
            var standard = field[opposite ? 1 : 0] == '!';
            var name = field[((opposite ? 1 : 0) + (standard ? 1 : 0))..];
            if (name.IndexOf('/') is not (> 0 and var slash))
            {
                bits.Add(new Said(name, 1, standard ? 1 : 0, opposite, null));
                continue;
            }
            var rest = name[(slash + 1)..];
            var values = rest.IndexOf('=') is > 0 and var equals ? rest[(equals + 1)..].Split('|') : null;
            if (values != null)
                rest = rest[..rest.IndexOf('=')];
            var otherwise = 0L;
            if (rest.IndexOf(',') is > 0 and var comma)
            {
                otherwise = rest[(comma + 1)..] == "*" ? -1 : long.Parse(rest.AsSpan(comma + 1), NumberStyles.None, CultureInfo.InvariantCulture);
                rest = rest[..comma];
            }
            bits.Add(new Said(name[..slash], int.Parse(rest, NumberStyles.None, CultureInfo.InvariantCulture), otherwise, false, values));
        }
        return [.. bits];
    }

    static Said[] Described(string fields) => described.TryGetValue(fields, out var known) ? known : described.GetOrAdd(fields, Describe(fields));

    /// <summary>What the attributes of an element say as the bits of a field (see <see cref="Flags"/>); null for an element that is missing with all it could say.</summary>
    public static ulong Gather(XElement? element, string fields)
    {
        ulong bits = 0;
        var bit = 0;
        foreach (var field in Described(fields))
        {
            var value = field.Otherwise < 0 ? 0 : field.Otherwise;
            if (field.Name != null && element != null && Attribute(element, field.Name) is { } text)
            {
                if (field.There)
                    value = 1;
                else if (field.Values != null)
                    value = Array.IndexOf(field.Values, text) is >= 0 and var index ? index : value;
                else if (field.Size == 1)
                    value = Truth(text) ? 1 : 0;
                else if (text.Length > 0)
                    value = (long)Math.Clamp(Number(field.Name, text), 0, (1L << field.Size) - 1);
            }
            if (field.Opposite)
                value ^= 1;
            bits |= (ulong)value << bit;
            bit += field.Size;
        }
        return bits;
    }

    /// <summary>Writes a field of bits.</summary>
    public void Put(int size, ulong bits)
    {
        for (var i = 0; i < size; i++)
            records!.U8((int)(bits >> 8 * i & 0xFF));
    }

    /// <summary>
    /// A field of flags, small numbers and choices in up to eight bytes, described from its lowest bit on, blanks between:
    /// <c>name</c> is a flag that is false where the attribute is missing, <c>!name</c> one that is true then,
    /// <c>^name</c> one whose bit says the opposite; <c>name/3</c> a number in three bits, <c>name/3,1</c> one that is 1
    /// where it is missing (and <c>name/3,*</c> one that is always written); <c>name/2=a|b|c</c> one of the values
    /// listed; <c>?name</c> says that the attribute is there, whose value follows (see <see cref="Optional"/>);
    /// <c>-5</c> five bits that say nothing, <c>+5</c> five that are always set.
    /// </summary>
    public ulong Flags(int size, string fields)
    {
        if (records != null)
        {
            var gathered = Gather(Element, fields);
            Put(size, gathered);
            return gathered;
        }
        var bits = Bits(size);
        if (Say(markup!, bits, fields) is { } more)
        {
            if (there == null)
                there = more;
            else
                there.UnionWith(more);
        }
        return bits;
    }

    /// <summary>The bits of a field of the record that is read.</summary>
    public ulong Bits(int size)
    {
        ulong bits = 0;
        var bytes = Take(size);
        for (var i = size - 1; i >= 0; i--)
            bits = bits << 8 | bytes[i];
        return bits;
    }

    /// <summary>Writes what bits say as the attributes of the element that is open (see <see cref="Flags"/>), and gives back those they say are there; null for none.</summary>
    public static HashSet<string>? Say(Markup markup, ulong bits, string fields)
    {
        HashSet<string>? there = null;
        var bit = 0;
        foreach (var field in Described(fields))
        {
            var value = (long)(bits >> bit & (field.Size >= 64 ? ulong.MaxValue : (1UL << field.Size) - 1));
            bit += field.Size;
            if (field.Opposite)
                value ^= 1;
            if (field.There && value != 0)
                (there ??= []).Add(field.Name!);
            if (field.Name == null || field.There || value == field.Otherwise)
                continue;
            if (field.Values == null)
                markup.Attr(field.Name, value);
            else if (value < field.Values.Length && field.Values[value].Length > 0)
                markup.Attr(field.Name, field.Values[value]);
        }
        return there;
    }

    /// <summary>The attributes the flags read so far say are there.</summary>
    HashSet<string>? there;

    /// <summary>Whether an attribute is there: the element that is written has it, or the flags of the record that is read say so ("?name").</summary>
    public bool Has(string attribute) => Writes ? Attribute(attribute) != null : there != null && there.Contains(attribute);

    /// <summary>A text that is in the record only where flags before it say so ("?name").</summary>
    public string? Optional(string attribute) => Has(attribute) ? Text(attribute) : null;

    /// <summary>Flags that say which of some attributes are there, each a bit from the lowest on; what they say is given back.</summary>
    public ulong There(int size, string attributes)
    {
        var names = attributes.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        ulong bits = 0;
        if (records == null)
        {
            var bytes = Take(size);
            for (var i = size - 1; i >= 0; i--)
                bits = bits << 8 | bytes[i];
            return bits;
        }
        for (var i = 0; i < names.Length; i++)
        {
            if (names[i] != "-" && Attribute(names[i]) != null)
                bits |= 1UL << i;
        }
        for (var i = 0; i < size; i++)
            records.U8((int)(bits >> 8 * i & 0xFF));
        return bits;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Cells

    /// <summary>An area in sixteen bytes (rows first), given as A1:B2; none is written as zeros.</summary>
    public RangeRef Area(string? attribute)
    {
        if (records != null)
        {
            var area = attribute != null && Attribute(attribute) is { } text && RangeRef.TryParse(text, out var parsed) ? parsed : default;
            Put(records, area);
            return area;
        }
        var read = Area(Take(16));
        if (attribute != null)
            markup!.Attr(attribute, read.ToMarkup());
        return read;
    }

    public static void Put(RecordWriter records, RangeRef area) => records.I32(area.Row).I32(area.LastRow).I32(area.Column).I32(area.LastColumn);

    static RangeRef Area(ReadOnlySpan<byte> bytes)
    {
        var area = new RangeRef(
            BinaryPrimitives.ReadInt32LittleEndian(bytes), BinaryPrimitives.ReadInt32LittleEndian(bytes[8..]),
            BinaryPrimitives.ReadInt32LittleEndian(bytes[4..]), BinaryPrimitives.ReadInt32LittleEndian(bytes[12..]));
        return area.Row >= 0 && area.Row <= area.LastRow && area.LastRow < Grid.Rows && area.Column >= 0 && area.Column <= area.LastColumn && area.LastColumn < Grid.Columns
            ? area
            : throw new InvalidDataException("A record names cells there are not.");
    }

    /// <summary>The areas an attribute lists with blanks between them.</summary>
    public static List<RangeRef> Listed(string? sqref)
    {
        var areas = new List<RangeRef>();
        foreach (var part in (sqref ?? "").Split((char[])[' ', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (RangeRef.TryParse(part, out var area))
                areas.Add(area);
        }
        return areas;
    }

    /// <summary>The first row and the first column of areas, which the relative references of what applies to them count from: B8 for "G8:G10 C9:F9 B12:B16".</summary>
    public static CellRef Corner(List<RangeRef> areas) => areas.Count > 0 ? new CellRef(areas.Min(a => a.Row), areas.Min(a => a.Column)) : default;

    /// <summary>Areas after their count, given with blanks between them (sqref); their corner is given back.</summary>
    public CellRef Areas(string attribute)
    {
        if (records != null)
        {
            var areas = Listed(Attribute(attribute));
            Put(records, areas);
            return Corner(areas);
        }
        var (text, first) = ReadAreas();
        markup!.Attr(attribute, text);
        return first;
    }

    public static void Put(RecordWriter records, List<RangeRef> areas)
    {
        records.I32(areas.Count);
        foreach (var area in areas)
            Put(records, area);
    }

    /// <summary>The areas of the record that is read, with blanks between them, and their corner.</summary>
    public (string Text, CellRef First) ReadAreas()
    {
        var number = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        if (number > (uint)Left / 16)
            throw new InvalidDataException("A record is cut short.");
        var text = new StringBuilder();
        CellRef first = default;
        for (var i = 0; i < number; i++)
        {
            var area = Area(Take(16));
            first = i == 0 ? new CellRef(area.Row, area.Column) : new CellRef(Math.Min(first.Row, area.Row), Math.Min(first.Column, area.Column));
            if (i > 0)
                text.Append(' ');
            text.Append(area.ToMarkup());
        }
        return (text.ToString(), first);
    }

    /// <summary>The cell some numbers of a record name, kept within the sheet.</summary>
    public static CellRef Place(int row, int column) => new(Math.Clamp(row, 0, Grid.Rows - 1), Math.Clamp(column, 0, Grid.Columns - 1));

    /// <summary>A cell by its row and its column in four bytes each; left out where it is A1.</summary>
    public CellRef Cell(string attribute, bool always = false)
    {
        if (records != null)
        {
            var cell = Attribute(attribute) is { } text && CellRef.TryParse(text, out var parsed) ? parsed : default;
            records.I32(cell.Row).I32(cell.Column);
            return cell;
        }
        var read = Place(I32(null), I32(null));
        if (always || read.Row != 0 || read.Column != 0)
            markup!.Attr(attribute, read.ToString());
        return read;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Colors

    /// <summary>What a color's bytes say where an element has none: the automatic one, or nothing at all.</summary>
    public const int Automatic = -1, NoColor = -2;

    /// <summary>
    /// A color in eight bytes: its kind, its index, its tint and the color itself as the workbook shows it; a child
    /// element in markup. Where the element has none it is the automatic color, or the indexed one given.
    /// </summary>
    public void Color(string child, int none = Automatic)
    {
        if (records != null)
        {
            PutColor(records, Child(child), Context.Styles, none);
            return;
        }
        var color = Take(8).ToArray();
        var kind = color[0] >> 1;
        if (none >= 0 ? kind == 1 && color[1] == none && color[2] == 0 && color[3] == 0 : kind == 0 || none == NoColor && kind == 1 && color[1] == 64)
            return;
        Later(markup => StylesPart.Color(markup, child, color));
    }

    /// <summary>
    /// Writes a color from the attributes of its element (auto, indexed, rgb, theme, tint). Excel writes beside a color of
    /// the theme or the palette what it looks like, tinted, for programs that know neither ("07 04 6566 DCE6F1 FF" is the
    /// theme's fourth accent, 80% lighter), and 255 for the index of one that has none.
    /// </summary>
    public static void PutColor(RecordWriter records, XElement? color, Stylesheet? styles, int none = Automatic)
    {
        if (color == null && none < 0)
        {
            records.U8(none == Automatic ? 1 : 0).U8(64).Zeros(6);
            return;
        }
        var read = color == null ? new StyleColor(ColorKind.Indexed, (uint)none) : Stylesheet.ReadColor(color)!.Value;
        // An index the palette does not have is the automatic color, and that one has no tint (measured with 99); 81 is
        // the color of the texts of notes.
        if (read.Kind == ColorKind.Automatic || read.Kind == ColorKind.Indexed && read.Value > 65 && read.Value != 81)
            read = StyleColor.Automatic;
        // The slight push keeps a tint whose digits were cut in the sixteen bits it was made from.
        var tint = (int)Math.Clamp(Math.Truncate(read.Tint * 32767 + Math.Sign(read.Tint) * 1e-4), short.MinValue, short.MaxValue);
        uint shown;
        switch (read.Kind)
        {
            case ColorKind.Rgb:
                // Every color covers what is under it, whatever its first two digits say (measured: "00FF0000" and "80FF0000" are red).
                shown = read.Value | 0xFF000000;
                records.U8(5).U8(255);
                break;
            case ColorKind.Indexed:
                shown = 0xFF000000 | (styles?.Resolve(read with { Tint = 0 }) ?? (read.Value == 65 ? 0xFFFFFFu : 0));
                records.U8(styles != null || color == null ? 3 : 2).U8((int)Math.Min(read.Value, 255));
                break;
            case ColorKind.Theme:
                // "06 04 01C0 000000 FF" where Excel does not say what it looks like: in sparklines.
                shown = 0xFF000000 | (styles?.Resolve(read) ?? 0);
                records.U8(styles != null ? 7 : 6).U8((int)Math.Min(read.Value, 255));
                break;
            default:
                // "01 40 0000 000000 00", and white behind the pattern of a fill.
                shown = none == 65 ? 0xFFFFFFu : 0;
                records.U8(1).U8(64);
                break;
        }
        records.U16(tint & 0xFFFF).U8((int)(shown >> 16 & 0xFF)).U8((int)(shown >> 8 & 0xFF)).U8((int)(shown & 0xFF)).U8((int)(shown >> 24));
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Formulas

    /// <summary>
    /// A formula: the length of its tokens, the tokens, the length of what stands behind them, that. In markup it is the
    /// text of a child element, or of an attribute where the name begins with "@"; none is written as no tokens.
    /// </summary>
    /// <param name="name">The child element, or "@" and the attribute.</param>
    /// <param name="place">What the formula is: how its references are kept depends on it.</param>
    /// <param name="row">The row of the cell its relative references are counted from.</param>
    /// <param name="column">The column of that cell.</param>
    public void Formula(string name, TokenPlace place, int row, int column)
    {
        if (records != null)
        {
            var text = name[0] == '@' ? Attribute(name[1..]) : Child(name)?.Value;
            Context.Put(records, text == null ? null : XString.Decode(text), place, row, column);
            return;
        }
        if (ReadFormula(place, row, column) is not { } read)
            return;
        if (name[0] == '@')
            markup!.Escaped(name[1..], read);
        else
            Later(markup => markup.Formula(name, read));
    }

    /// <summary>The text of a formula of the record that is read; null for none.</summary>
    public string? ReadFormula(TokenPlace place, int row, int column)
    {
        var count = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        if (count > (uint)Left)
            throw new InvalidDataException("A record is cut short.");
        var tokens = Take((int)count);
        ReadOnlySpan<byte> extra = [];
        if (Left >= 4)
        {
            count = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
            if (count > (uint)Left)
                throw new InvalidDataException("A record is cut short.");
            extra = Take((int)count);
        }
        return tokens.Length == 0 ? null : Context.Read(tokens, extra, place, row, column);
    }
}
