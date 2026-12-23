using System.Buffers.Binary;
using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Xls;
using XlsxCheck.Tokens;

namespace XlsxCheck.Xls;

/// <summary>
/// The records of an .xls file as they are compared with those of another file of the same workbook: what a record names by a
/// number of its file (a font, a format, a text) told by what it is, and places in the file left out.
/// </summary>
sealed partial class XlsRecords
{
    public sealed record Entry(int Type, byte[] Data);

    public sealed class Sheet
    {
        public string Name = "";
        public readonly List<Entry> Records = [];

        /// <summary>The cells: the kind of the record, the value and the number of the format.</summary>
        public readonly Dictionary<(int Row, int Column), (string Kind, string Value, int Xf)> Cells = [];
    }

    public readonly List<Entry> Globals = [];
    public readonly List<Sheet> Sheets = [];
    readonly List<byte[]> fonts = [];
    readonly Dictionary<int, string> formats = [];
    readonly List<byte[]> xfs = [];
    readonly Dictionary<int, byte[]> extensions = [];
    readonly XlsBook book;

    /// <summary>What the formulas of the file name by numbers.</summary>
    readonly FileNames names = new();

    public XlsRecords(byte[] file)
    {
        var stream = XlsCrypto.Decrypt(XlsFile.Stream(file, out _), null);
        book = XlsReader.Read(stream);
        names.Sheets.AddRange(book.Sheets.Select(s => s.Name));
        var link = 0;
        foreach (var support in book.SupBooks)
        {
            names.Links.Add(new FileNames.Link
            {
                Kind = support.Kind switch { 1 => FileNames.Kind.Own, 2 => FileNames.Kind.AddIn, _ => FileNames.Kind.Other },
                Number = support.Kind == 0 ? ++link : 0, Sheets = support.Sheets, Names = [.. support.Names.Select(n => (n.Name, n.Sheet - 1))],
            });
        }
        names.Places.AddRange(book.ExternSheets);
        names.Names.AddRange(book.Names.Select(n => (n.Name, n.Sheet - 1)));
        List<Entry>? target = null;
        var depth = 0;
        var starts = new Dictionary<int, Sheet>();
        for (var at = 0; at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            var data = stream.AsSpan(at + 4, Math.Min(size, stream.Length - at - 4)).ToArray();
            if (type == 0x0809 && depth++ == 0)
                target = at == 0 ? Globals : starts.TryGetValue(at, out var sheet) ? sheet.Records : [];
            if (type is 0x003C or 0x0812 or 0x087F or 0x0875 && target is { Count: > 0 })
            {
                var last = target[^1];
                target[^1] = last with { Data = [.. last.Data, .. data.AsSpan(Math.Min(data.Length, type switch { 0x003C => 0, 0x0812 => 4, _ => 12 }))] };
            }
            else
                target?.Add(new Entry(type, data));
            if (type == 0x0085 && depth == 1)
            {
                var name = book.Sheets.ElementAtOrDefault(Sheets.Count)?.Name ?? "";
                var made = new Sheet { Name = name };
                Sheets.Add(made);
                starts[BinaryPrimitives.ReadInt32LittleEndian(data)] = made;
            }
            if (type == 0x000A)
                depth--;
            at += 4 + size;
        }
        foreach (var (type, data) in Globals)
        {
            switch (type)
            {
                case 0x0031:
                    fonts.Add(data);
                    break;
                case 0x041E:
                    formats[U16(data, 0)] = Encoding.Unicode.GetString((data[4] & 1) != 0 ? data[5..] : [.. data[5..].SelectMany(b => new byte[] { b, 0 })]);
                    break;
                case 0x00E0:
                    xfs.Add(data);
                    break;
                case 0x087D:
                    extensions[U16(data, 14)] = data[18..];
                    break;
            }
        }
        foreach (var sheet in Sheets)
            Cells(sheet);
    }

    static int U16(byte[] data, int at) => BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));

    void Cells(Sheet sheet)
    {
        (int, int)? last = null;
        var shared = new Dictionary<(int, int), byte[]>();
        foreach (var (type, data) in sheet.Records)
        {
            if (type == 0x0006)
                last = (U16(data, 0), U16(data, 2));
            else if (type == 0x04BC && last is { } anchor)
                shared[anchor] = data;
        }
        // A cell of a shared formula has the formula as it is at the cell, however many share it.
        string Own(byte[] data) => U16(data, 20) == 5 && data[22] == 1 && shared.TryGetValue((U16(data, 23), U16(data, 25)), out var formula)
            ? Formula(formula, 8, (U16(data, 0), U16(data, 2))).Replace("n:", "") : Formula(data, 20, null);
        foreach (var (type, data) in sheet.Records)
        {
            if (type == 0x0809 && data != sheet.Records[0].Data)
                break;
            void Put(int column, string kind, string value, int xf) => sheet.Cells[(U16(data, 0), column)] = (kind, value, xf);
            switch (type)
            {
                case 0x0203:
                    Put(U16(data, 2), "Number", Convert.ToHexString(data[6..]), U16(data, 4));
                    break;
                case 0x027E:
                    Put(U16(data, 2), "Rk", Convert.ToHexString(data[6..]), U16(data, 4));
                    break;
                case 0x00BD:
                    for (var i = 0; i < (data.Length - 6) / 6; i++)
                        Put(U16(data, 2) + i, "MulRk", Convert.ToHexString(data.AsSpan(6 + 6 * i, 4)), U16(data, 4 + 6 * i));
                    break;
                case 0x00BE:
                    for (var i = 0; i < (data.Length - 6) / 2; i++)
                        Put(U16(data, 2) + i, "MulBlank", "", U16(data, 4 + 2 * i));
                    break;
                case 0x0201:
                    Put(U16(data, 2), "Blank", "", U16(data, 4));
                    break;
                case 0x0205:
                    Put(U16(data, 2), "BoolErr", Convert.ToHexString(data[6..]), U16(data, 4));
                    break;
                case 0x00FD:
                    {
                        var number = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(6));
                        var text = (uint)number < (uint)book.Strings.Count ? book.Strings[number] : null;
                        Put(U16(data, 2), "LabelSst", text == null ? "?" : text.Text + string.Concat((text.Runs ?? []).Select(r => $" [{r.At}: {Font(r.Font)}]"))
                            + (text.Phonetic is { Length: >= 6 } said ? " {" + Font(U16(said, 4)) + " " + Convert.ToHexString(said.AsSpan(6)) + "}" : ""), U16(data, 4));
                        break;
                    }
                case 0x0006:
                    last = (U16(data, 0), U16(data, 2));
                    Put(U16(data, 2), "Formula", Value(data) + " " + Own(data), U16(data, 4));
                    break;
                case 0x0207:
                    if (last is { } place && sheet.Cells.TryGetValue(place, out var cell))
                        sheet.Cells[place] = cell with { Value = cell.Value + " \"" + Encoding.Latin1.GetString(data, 3, Math.Min(60, data.Length - 3)) + "\"" };
                    break;
            }
        }
    }

    /// <summary>The value and the flags in a formula's record; of a value that is no number only what counts.</summary>
    static string Value(byte[] data) => (U16(data, 12) != 0xFFFF ? BinaryPrimitives.ReadDoubleLittleEndian(data.AsSpan(6)).ToString("R", System.Globalization.CultureInfo.InvariantCulture)
        : data[6] switch { 0 => "text", 1 => data[8] != 0 ? "true" : "false", 2 => "error " + data[8].ToString("X2"), 3 => "nothing", _ => "?" }) + " " + (U16(data, 14) & 3);

    /// <summary>The formula behind its length at a place of a record as text, with the names behind the numbers of this file.</summary>
    string Formula(byte[] data, int at, (int, int)? from)
    {
        var length = U16(data, at);
        if (at + 2 + length > data.Length)
            return "cut short " + Convert.ToHexString(data.AsSpan(at));
        try
        {
            var (tokens, extra) = TokenList.Plain(data.AsSpan(at + 2, length), data.AsSpan(at + 2 + length), TokenFormat.Xls);
            return TokenList.Text(tokens, extra, TokenFormat.Xls, names, from);
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentException or IndexOutOfRangeException)
        {
            return "unreadable " + Convert.ToHexString(data.AsSpan(at + 2));
        }
    }

    string Font(int number)
    {
        var place = number > 4 ? number - 1 : number;
        if (place >= fonts.Count)
            return "font?";
        var f = fonts[place];
        var name = Encoding.Unicode.GetString((f[15] & 1) != 0 ? f[16..] : [.. f[16..].SelectMany(b => new byte[] { b, 0 })]);
        return $"{name} {U16(f, 0)} flags {U16(f, 2):X} color {U16(f, 4)} weight {U16(f, 6)} script {U16(f, 8)} underline {f[10]} family {f[11]} set {f[12]}";
    }

    /// <summary>What a format says, part by part.</summary>
    public IEnumerable<(string Part, string Text)> Format(int number)
    {
        if (number >= xfs.Count)
        {
            yield return ("XF", "none");
            yield break;
        }
        var x = xfs[number];
        yield return ("XF.Font", Font(U16(x, 0)));
        yield return ("XF.Number", formats.TryGetValue(U16(x, 2), out var code) ? code.Replace("\\", "").ToLowerInvariant() : "#" + U16(x, 2));
        yield return ("XF.Protection", (U16(x, 4) & 0xF).ToString("X"));
        yield return ("XF.Alignment", Convert.ToHexString(x.AsSpan(6, 3)));
        yield return ("XF.Used", x[9].ToString("X2"));
        yield return ("XF.Border", Convert.ToHexString(x.AsSpan(10, 6)) + " " + (U16(x, 16) & 0x01FF).ToString("X"));
        yield return ("XF.Fill", $"{x[17] >> 2} {U16(x, 18) & 0x7F} {U16(x, 18) >> 7 & 0x7F} {U16(x, 18) >> 14}");
        yield return ("XF.Extension", (x[17] >> 1 & 1) + " " + (extensions.TryGetValue(number, out var extension) ? Convert.ToHexString(extension) : ""));
    }

    /// <summary>A record's name.</summary>
    public static string Name(int type) => Names.TryGetValue(type, out var name) ? name : type.ToString("X4");

    static readonly Dictionary<int, string> Names = typeof(XlsReader).Assembly.GetType("FreeSlate.Xlsx.Xls.Rt")!
        .GetFields(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static).Where(f => f.IsLiteral)
        .GroupBy(f => (int)(ushort)f.GetRawConstantValue()!).ToDictionary(g => g.Key, g => g.First().Name);

    /// <summary>The data of a record without what depends on the file (places, numbers of formats) or on who and what wrote it; null for records not compared so.</summary>
    string? Data(Entry entry)
    {
        var (type, data) = entry;
        switch (type)
        {
            case 0x0221:
                return $"{Convert.ToHexString(data.AsSpan(0, 6))} {U16(data, 6) & 3} " + Formula(data, 12, null);
            case 0x04BC:
                return $"{Convert.ToHexString(data.AsSpan(0, 6))} {data[7]} " + Formula(data, 8, (U16(data, 0), data[4]));
            case 0x0236:
                // The second cell of a table with one input says nothing.
                return Convert.ToHexString(data.AsSpan(0, (U16(data, 6) & 8) != 0 ? 16 : 12));
            case 0x0018:
                {
                    var text = data[3] * ((data[14] & 1) + 1);
                    return $"{U16(data, 0):X} {data[2]} " + (U16(data, 4) == 0 ? "" : Formula([.. data[4..6], .. data[(15 + text)..]], 0, (0, 0)));
                }
            case 0x01BE:
                {
                    var at = 4;
                    for (var i = 0; i < 4; i++)
                        at += 3 + U16(data, at) * ((data[at + 2] & 1) + 1);
                    var formulas = "";
                    var end = at;
                    for (var i = 0; i < 2; i++)
                        end += 4 + U16(data, end);
                    var from = (U16(data, end + 2), U16(data, end + 6));
                    for (var i = 0; i < 2; i++)
                    {
                        // Two bytes between the length and the formula say nothing.
                        formulas += " [" + (U16(data, at) == 0 ? "" : Formula([.. data[at..(at + 2)], .. data[(at + 4)..(at + 4 + U16(data, at))]], 0, from)) + "]";
                        at += 4 + U16(data, at);
                    }
                    return BinaryPrimitives.ReadInt32LittleEndian(data).ToString("X") + formulas + " " + Convert.ToHexString(data.AsSpan(end));
                }
            case 0x0017:
                return string.Join(", ", names.Places.Select(p => p.Link + "!" + p.First + ":" + p.Last).Order(StringComparer.Ordinal));
            // Fonts, formats and styles are compared where they are used; texts with the cells; where cells stand is no part of what is said.
            // What the settings of the asked Excel are, not the workbook's: how it calculates, its country.
            case 0x0031 or 0x041E or 0x00E0 or 0x087D or 0x087C or 0x00FC or 0x00FF or 0x005C or 0x01C1 or 0x00D7 or 0x003C or 0x0293:
            case 0x005E or 0x000C or 0x000D or 0x000F or 0x0010 or 0x0011 or 0x005F or 0x008C or 0x089A:
            case 0x0203 or 0x027E or 0x00BD or 0x00BE or 0x0201 or 0x0205 or 0x00FD or 0x0006 or 0x0207:
                return null;
            case 0x020B:
                return Convert.ToHexString(data.AsSpan(0, Math.Min(12, data.Length))) + " " + (data.Length - 16) / 4;
            case 0x0085:
                return Convert.ToHexString(data.AsSpan(4));
            case 0x0208:
                // Which columns a row reaches over Excel takes from what the .xlsx says of it. Heights are whole pixels of its screen.
                return $"{Points(U16(data, 6))} {U16(data, 12):X} {U16(data, 14) >> 12:X}";
            case 0x0225:
                return $"{U16(data, 0):X} {Points(U16(data, 2))}";
            case 0x003D:
                // Which tab is the first shown Excel finds itself where the .xlsx does not say it.
                return Convert.ToHexString(data.AsSpan(8, 4)) + " " + Convert.ToHexString(data.AsSpan(14));
            case 0x023E when data.Length >= 14:
                return Convert.ToHexString(data.AsSpan(0, 14));
            case 0x088B:
                return Convert.ToHexString(data.AsSpan(12, 2)) + " " + (data[14] & 7);
            case 0x089C:
                return Convert.ToHexString(data.AsSpan(12, 16)) + " " + (data[28] & 15) + " " + Convert.ToHexString(data.AsSpan(30));
            case 0x00A1:
                {
                    var flags = U16(data, 10);
                    if ((flags & 4) != 0)
                        return "nothing";
                    var paper = $"paper {U16(data, 0)} scale {U16(data, 2)} resolution {U16(data, 12)} {U16(data, 14)} copies {U16(data, 32)} ";
                    return $"{paper}first {U16(data, 4)} fit {U16(data, 6)} {U16(data, 8)} flags {flags & 0xEFF:X} header {BitConverter.ToDouble(data, 16)} footer {BitConverter.ToDouble(data, 24)}";
                }
            case 0x007D:
                // Widths are whole pixels of the asked Excel's screen in its font; ours are what the .xlsx says.
                return $"{U16(data, 0)}-{U16(data, 2)} {Math.Round(U16(data, 4) / 256.0)} {U16(data, 8):X4}";
            case 0x0055 or 0x0099:
                return Math.Round(U16(data, 0) / 256.0).ToString();
            case 0x0041:
                return $"{Math.Round(U16(data, 0) / 300.0)} {Math.Round(U16(data, 2) / 300.0)} {Convert.ToHexString(data.AsSpan(4))}";
            case 0x00E5:
                return string.Join(" ", Enumerable.Range(0, U16(data, 0)).Select(i => Convert.ToHexString(data.AsSpan(2 + 8 * i, 8))).Order(StringComparer.Ordinal));
            case 0x00EF:
                return $"{Font(U16(data, 0))} {Convert.ToHexString(data.AsSpan(2))}";
            case 0x088D:
                return Convert.ToHexString(data.AsSpan(12));
            case 0x0896:
                return BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(12)).ToString();
            case 0x0892:
                // A style of Excel's own has the name its language gives it.
                return (data[12] & 1) != 0 ? Convert.ToHexString(data.AsSpan(12, 4)) + " " + Convert.ToHexString(data.AsSpan(18 + 2 * U16(data, 16))) : Convert.ToHexString(data.AsSpan(12));
            default:
                return Convert.ToHexString(data);
        }
    }

    /// <summary>A height in steps of three quarters of a point, a pixel of a screen of 96 dots per inch.</summary>
    static double Points(int twips) => Math.Round(twips / 15.0) * 0.75;

    /// <summary>One thing to compare: where, what kind of record, which of them, what it says.</summary>
    public readonly record struct Fact(string Kind, string Key, string Text);

    IEnumerable<Fact> Facts(List<Entry> records)
    {
        var counts = new Dictionary<int, int>();
        var differential = records.Where(r => r.Type == 0x088D).Select(r => Convert.ToHexString(r.Data.AsSpan(12))).ToList();
        foreach (var fact in Conditions(records))
            yield return fact;
        foreach (var entry in records)
        {
            if (entry.Type is 0x01B0 or 0x01B1 or 0x0879 or 0x087A or 0x087B || Data(entry) is not { } text)
                continue;
            var number = counts[entry.Type] = counts.GetValueOrDefault(entry.Type) + 1;
            if (entry.Type == 0x088D)
            {
                // Differential formats are found by what they say, their order is each writer's own.
                yield return new Fact("Dxf", text, "");
                continue;
            }
            if (entry.Type == 0x0890 && U16(entry.Data, 20) is var format && format < differential.Count)
                text = $"{U16(entry.Data, 12)} {U16(entry.Data, 16)} {differential[format]}";
            // Names are in the order of each writer.
            if (entry.Type == 0x0018 && number <= names.Names.Count)
            {
                yield return new Fact("Lbl", names.Names[number - 1].Name + "@" + names.Names[number - 1].Scope, text);
                continue;
            }
            var key = entry.Type is 0x0892 ? (entry.Data[12] & 1) != 0 ? $"{entry.Data[14]}.{entry.Data[15]}" : Encoding.Unicode.GetString(entry.Data, 18, 2 * U16(entry.Data, 16)) : entry.Type is 0x0208 ? "row " + (U16(entry.Data, 0) + 1) : entry.Type is 0x007D ? "column " + (U16(entry.Data, 0) + 1) : number.ToString();
            yield return new Fact(Name(entry.Type), key, text);
        }
    }

    /// <summary>Compares two files: for every kind of record how many are the same, and what differs.</summary>
    public static void Compare(XlsRecords ours, XlsRecords theirs, Action<string, bool> count, Action<string, string, string, string> differs)
    {
        void Lists(string place, IEnumerable<Fact> a, IEnumerable<Fact> b)
        {
            var mine = new Dictionary<(string, string), string>();
            foreach (var fact in a)
                mine.TryAdd((fact.Kind, fact.Key), fact.Text);
            foreach (var fact in b)
            {
                var had = mine.Remove((fact.Kind, fact.Key), out var text);
                // Excel gives a workbook every style of its own; ours are those the workbook has.
                if (fact.Kind == "StyleExt" && !had)
                    continue;
                if (fact.Kind == "Setup" && (fact.Text == "nothing") != (text == "nothing"))
                    continue;
                count(fact.Kind, had && text == fact.Text);
                if (!had || text != fact.Text)
                    differs(fact.Kind, place + " " + fact.Key, had ? text! : "none", fact.Text);
            }
            foreach (var ((kind, key), text) in mine)
            {
                // Differential formats nothing uses, or only a table's columns, Excel leaves out.
                if (kind == "Dxf")
                    continue;
                count(kind, false);
                differs(kind, place + " " + key, text, "none");
            }
        }
        Lists("globals", ours.Facts(ours.Globals), theirs.Facts(theirs.Globals));
        var formats = new Dictionary<(int, int), string>();
        for (var i = 0; i < Math.Max(ours.Sheets.Count, theirs.Sheets.Count); i++)
        {
            if (i >= ours.Sheets.Count || i >= theirs.Sheets.Count)
            {
                count("sheet", false);
                differs("sheet", "sheet " + (i + 1), i < ours.Sheets.Count ? "there" : "none", i < theirs.Sheets.Count ? "there" : "none");
                continue;
            }
            var (a, b) = (ours.Sheets[i], theirs.Sheets[i]);
            var place = "sheet " + (i + 1);
            Lists(place, ours.Facts(a.Records), theirs.Facts(b.Records));
            foreach (var (at, cell) in b.Cells)
            {
                var name = place + " " + new CellRef(at.Row, at.Column);
                if (!a.Cells.TryGetValue(at, out var mine))
                {
                    count("cell " + cell.Kind, false);
                    differs("cell " + cell.Kind, name, "none", cell.Value);
                    continue;
                }
                var same = mine.Kind == cell.Kind && mine.Value == cell.Value;
                count("cell " + cell.Kind, same);
                if (!same)
                    differs("cell " + cell.Kind, name, mine.Kind + " " + mine.Value, cell.Kind + " " + cell.Value);
                formats.TryAdd((mine.Xf, cell.Xf), name);
            }
            foreach (var (at, cell) in a.Cells.Where(c => !b.Cells.ContainsKey(c.Key)))
            {
                count("cell " + cell.Kind, false);
                differs("cell " + cell.Kind, place + " " + new CellRef(at.Row, at.Column), cell.Value, "none");
            }
            // The formats of rows and columns.
            foreach (var (type, at, xf) in new[] { (0x0208, 0, 14), (0x007D, 0, 6) })
            {
                var others = b.Records.Where(r => r.Type == type).GroupBy(r => U16(r.Data, at)).ToDictionary(g => g.Key, g => g.First().Data);
                foreach (var record in a.Records.Where(r => r.Type == type))
                {
                    if (others.TryGetValue(U16(record.Data, at), out var other))
                        formats.TryAdd((U16(record.Data, xf) & 0xFFF, U16(other, xf) & 0xFFF), $"{place} {(type == 0x0208 ? "row" : "column")} {U16(record.Data, at) + 1}");
                }
            }
        }
        foreach (var ((mine, other), place) in formats)
        {
            foreach (var ((part, a), (_, b)) in ours.Format(mine).Zip(theirs.Format(other)))
            {
                count(part, a == b);
                if (a != b)
                    differs(part, place, a, b);
            }
        }
    }
}
