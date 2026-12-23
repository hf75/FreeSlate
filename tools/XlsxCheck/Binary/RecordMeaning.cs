using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Xlsb;
using XlsxCheck.Tokens;

namespace XlsxCheck.Binary;

/// <summary>
/// What the records of a binary workbook say, with what they name by number written out: a cell's text and format, a
/// format's font, a name in a formula, the target of a relationship. Excel numbers all of these anew whenever it saves,
/// so that two files of the same contents can only be held against each other this way.
/// </summary>
sealed partial class RecordMeaning
{
    readonly OpcPackage package;
    readonly FileNames names;
    readonly List<string> texts = [], fonts = [], fills = [], borders = [], cellStyles = [], cells = [], differential = [];
    readonly Dictionary<int, string> formats = [];
    readonly Dictionary<uint, string> tables = [];
    readonly Dictionary<string, Dictionary<string, string>> targets = new(StringComparer.OrdinalIgnoreCase);

    public RecordMeaning(byte[] file)
    {
        package = OpcPackage.Open(file);
        names = TokenCheck.ReadXlsb(file).Names;
        var workbook = package.FirstRelationship("/", "officeDocument")!.Target;
        if (package.FirstRelationship(workbook, "styles") is { External: false } styles && package.Exists(styles.Target))
            Styles(package.ReadBytes(styles.Target));
        if (package.FirstRelationship(workbook, "sharedStrings") is { External: false } strings && package.Exists(strings.Target))
        {
            var reader = new RecordReader(package.ReadBytes(strings.Target));
            while (reader.Read())
            {
                if (reader.Type == Brt.SSTItem)
                    texts.Add(Item(reader.Data));
            }
        }
        foreach (var part in package.PartNames.Where(p => p.Contains("/tables/", StringComparison.OrdinalIgnoreCase) && p.EndsWith(".bin", StringComparison.OrdinalIgnoreCase)))
        {
            var reader = new RecordReader(package.ReadBytes(part));
            if (!reader.Read())
                continue;
            while (reader.Type != Brt.BeginList && reader.Read())
            {
            }
            var data = reader.Data;
            data.Skip(20);
            var id = data.U32();
            data.Skip(4 + 4 + 4 + 24 + 4);
            tables[id] = data.NullableText() ?? data.NullableText() ?? "";
        }
    }

    void Styles(byte[] part)
    {
        var reader = new RecordReader(part);
        var own = false;
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.Fmt:
                    var id = data.U16();
                    formats[id] = data.Text();
                    break;
                case Brt.Font:
                    fonts.Add(Hex(reader.Bytes));
                    break;
                case Brt.Fill:
                    fills.Add(Hex(reader.Bytes));
                    break;
                case Brt.Border:
                    borders.Add(Border(reader.Bytes));
                    break;
                case Brt.DXF:
                    differential.Add(Hex(reader.Bytes));
                    break;
                case Brt.BeginCellStyleXFs:
                    own = false;
                    break;
                case Brt.BeginCellXFs:
                    own = true;
                    break;
                case Brt.XF:
                    (own ? cells : cellStyles).Add(Format(data, own));
                    break;
            }
        }
    }

    /// <summary>A border; the color of a side without a line means nothing.</summary>
    static string Border(ReadOnlySpan<byte> bytes)
    {
        var copy = bytes.ToArray();
        for (var at = 1; at + 10 <= copy.Length; at += 10)
        {
            if (copy[at] == 0)
                copy.AsSpan(at, 10).Clear();
        }
        return Hex(copy);
    }

    static string Hex(ReadOnlySpan<byte> bytes) => Convert.ToHexString(bytes);

    static string At(List<string> list, int index) => index >= 0 && index < list.Count ? list[index] : "?" + index;

    string Format(Fields data, bool own)
    {
        int parent = data.U16(), format = data.U16(), font = data.U16(), fill = data.U16(), border = data.U16();
        return $"{(own ? "{" + At(cellStyles, parent) + "} " : "")}{formats.GetValueOrDefault(format, format.ToString(CultureInfo.InvariantCulture))}; {At(fonts, font)}; {At(fills, fill)}; {At(borders, border)}; {Hex(data.Rest)}";
    }

    /// <summary>A text with the fonts of its runs.</summary>
    string Item(Fields data)
    {
        int flags = data.U8();
        var text = new StringBuilder(data.Text());
        if ((flags & 1) != 0)
        {
            for (var n = data.Count(4); n > 0; n--)
                text.Append($" |{data.U16()} {At(fonts, data.U16())}");
        }
        if ((flags & 2) != 0)
        {
            text.Append(" phonetic ").Append(data.Text());
            for (var n = data.Count(6); n > 0; n--)
                text.Append($" |{data.U16()} {data.U16()} {data.U16()}");
            text.Append($" {At(fonts, data.U16())} {data.U16() & 0xF}");
        }
        return text.ToString();
    }

    /// <summary>The same part of another workbook: how relationships are numbered differs.</summary>
    string Target(string part, string id)
    {
        if (!targets.TryGetValue(part, out var known))
        {
            known = package.Relationships(part).DistinctBy(r => r.Id).ToDictionary(r => r.Id, r => r.External ? r.Target : r.Type[(r.Type.LastIndexOf('/') + 1)..], StringComparer.Ordinal);
            targets.Add(part, known);
        }
        return known.GetValueOrDefault(id, id);
    }

    [GeneratedRegex(@"\bid(\d+)")]
    private static partial Regex TableId();

    string Formula(ref Fields data, (int, int)? from = null)
    {
        var tokens = data.Bytes(data.Count()).ToArray();
        var extra = data.Left < 4 ? [] : data.Bytes(data.Count()).ToArray();
        if (tokens.Length == 5 && tokens[0] is 0x01 or 0x02)
            return Hex(tokens) + " " + Hex(extra);
        (tokens, extra) = TokenList.Plain(tokens, extra, TokenFormat.Xlsb);
        return TableId().Replace(TokenList.Text(tokens, extra, TokenFormat.Xlsb, names, from), m => "id<" + tables.GetValueOrDefault(uint.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), "?") + ">");
    }

    string Cell(ref Fields data)
    {
        var column = data.I32();
        var format = data.I32();
        return $"{column} [{At(cells, format & 0xFFFFFF)}] {format >>> 24} ";
    }

    /// <summary>What a record says; its bytes where it names nothing by number.</summary>
    public string Text(string part, int type, byte[] bytes)
    {
        try
        {
            var data = new Fields(bytes);
            if (part.Contains("/revisions/", StringComparison.OrdinalIgnoreCase))
                return Logged(ref data, type) ?? Related(part, bytes);
            switch (type)
            {
                case Brt.CellIsst:
                    return Cell(ref data) + At(texts, data.I32());
                case Brt.CellBlank or Brt.CellRk or Brt.CellReal or Brt.CellBool or Brt.CellError or Brt.CellSt:
                    return Cell(ref data) + Hex(data.Rest);
                case Brt.FmlaNum or Brt.FmlaBool or Brt.FmlaError or Brt.FmlaString:
                    var cell = Cell(ref data);
                    var value = type == Brt.FmlaString ? data.Text() : Hex(data.Bytes(type == Brt.FmlaNum ? 8 : 1));
                    var flags = data.U16();
                    return $"{cell}{value} {flags} {Formula(ref data)}";
                case Brt.ShrFmla or Brt.ArrFmla:
                    var area = Hex(data.Bytes(16));
                    var always = type == Brt.ArrFmla ? data.U8() & 1 : 0;
                    return $"{area} {always} {Formula(ref data)}";
                case Brt.RowHdr:
                    // The columns a row reaches over are left out: Excel counts cells among them that it does not write.
                    var row = data.I32();
                    return $"{row} [{At(cells, data.I32())}] {Hex(data.Bytes(5))}";
                case Brt.WsDim:
                    return "";
                case Brt.CommentText:
                    return Item(data);
                case Brt.ColInfo:
                    var columns = Hex(data.Bytes(12));
                    return $"{columns} [{At(cells, data.I32())}] {Hex(data.Rest)}";
                case Brt.SSTItem:
                    return Item(data);
                case Brt.XF:
                    return Format(data, own: false);
                case Brt.Border:
                    return Border(bytes);
                case Brt.Style:
                    return $"{At(cellStyles, data.I32())} {Hex(data.Rest)}";
                case Brt.Name:
                    var head = Hex(data.Bytes(5));
                    var scope = data.I32();
                    var name = data.Text();
                    return $"{head} {scope} {name} {Formula(ref data)} {Hex(data.Rest)}";
                case Brt.CalcProp:
                    // How many threads calculate: those of the machine.
                    bytes = [.. bytes];
                    bytes.AsSpan(20, 4).Clear();
                    return Hex(bytes);
                case Brt.ListCCFmla or Brt.ListTrFmla:
                    var array = data.U8() & 2;
                    return $"{array} {Formula(ref data)}";
            }
        }
        catch (InvalidDataException)
        {
            // Then its bytes say what it is.
        }
        return Related(part, bytes);
    }

    /// <summary>A record of a shared workbook's history without what says nothing in Excel's: the characters behind a font's name, the results of formulas, the numbers of what formulas say in words; null for one that has none of these.</summary>
    static string? Logged(ref Fields data, int type)
    {
        switch (type)
        {
            case Brt.RRChgCell:
                var text = new StringBuilder(Hex(data.Bytes(34)));
                while (data.Left >= 104)
                {
                    var length = data.U16();
                    text.Append(" font ").Append(Wide.Read(data.Bytes(62)[..(2 * Math.Min((int)length, 31))])).Append(' ').Append(Hex(data.Bytes(40)));
                }
                return text.Append(' ').Append(Hex(data.Rest)).ToString();
            case Brt.FmlaNum:
                var place = Hex(data.Bytes(8));
                data.Skip(10);
                return place + " " + Told(ref data);
            case Brt.RRDefName:
                var head = Hex(data.Bytes(37));
                var name = data.Text();
                var said = Told(ref data);
                for (var i = 0; i < 5; i++)
                    said += "|" + data.NullableText();
                return $"{head} {name} {said} | {Told(ref data)} {Hex(data.Rest)}";
        }
        return null;
    }

    static string Told(ref Fields data)
    {
        var (tokens, extra) = (data.Bytes(data.Count()).ToArray(), data.Bytes(data.Count()).ToArray());
        foreach (var token in TokenList.Read(tokens, TokenFormat.Xlsb))
        {
            var own = tokens.AsSpan(token.Start + 1, token.End - token.Start - 1);
            if (token.Kind is 0x23 or 0x39 or 0x3C or 0x3D or 0x2A or 0x2B or 0x20)
                own.Clear();
            else if (token.Kind is 0x3A or 0x3B)
                own[..2].Clear();
            else if (token.Kind == 0x19 && own[0] is 0x01 or 0x10)
                own[1..].Clear();
            else if (token.Kind is 0x26 or 0x28)
                own[..4].Clear();
        }
        return Hex(tokens) + " " + Hex(extra);
    }

    /// <summary>The bytes with the identifiers of relationships replaced by what they lead to.</summary>
    string Related(string part, byte[] bytes)
    {
        var text = new StringBuilder();
        var from = 0;
        for (var i = 0; i + 10 <= bytes.Length; i++)
        {
            if (bytes[i] is 0 or > 40 || bytes[i + 1] != 0 || bytes[i + 2] != 0 || bytes[i + 3] != 0 || !bytes.AsSpan(i + 4).StartsWith("r\0I\0d\0"u8) || i + 4 + 2 * bytes[i] > bytes.Length)
                continue;
            var id = Encoding.Unicode.GetString(bytes, i + 4, 2 * bytes[i]);
            text.Append(Hex(bytes.AsSpan(from, i - from))).Append(" <").Append(Target(part, id)).Append("> ");
            i += 3 + 2 * bytes[i];
            from = i + 1;
        }
        return text.Append(Hex(bytes.AsSpan(from))).ToString();
    }
}
