using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Tokens;

/// <summary>What the formulas of a binary workbook name by number, as the file keeps it.</summary>
public sealed class FileNames
{
    public enum Kind { Own, Same, AddIn, Other }

    public sealed class Link
    {
        public Kind Kind;
        public int Number;
        public List<string> Sheets = [];
        public List<(string Name, int Sheet)> Names = [];
    }

    public List<string> Sheets = [];
    public List<Link> Links = [];
    public List<(int Link, int First, int Last)> Places = [];
    public List<(string Name, int Scope)> Names = [];
}

/// <summary>One token of a formula: its number without the class, the class (0 where it has none), where it begins and ends.</summary>
readonly record struct Token(int Kind, int Class, int Start, int End);

/// <summary>
/// Reads the tokens of a formula one by one, to show them and to compare them: a short text for each, with the class
/// of a value's token as .r, .v or .a behind it, and which bytes mean nothing.
/// </summary>
static class TokenList
{
    static readonly string[] Operators = ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", "isect", "union", "range", "u+", "u-", "%", "()", "miss"];

    static int U16(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadUInt16LittleEndian(b[at..]);
    static int I32(ReadOnlySpan<byte> b, int at) => BinaryPrimitives.ReadInt32LittleEndian(b[at..]);

    public static List<Token> Read(ReadOnlySpan<byte> b, TokenFormat format)
    {
        var xls = format == TokenFormat.Xls;
        var tokens = new List<Token>();
        for (var i = 0; i < b.Length;)
        {
            var start = i;
            int p = b[i++];
            var (kind, cls) = p >= 0x20 ? (p & 0x1F | 0x20, p >> 5 & 3) : (p, 0);
            i += kind switch
            {
                >= 0x03 and <= 0x16 => 0,
                0x01 or 0x02 => 4,
                0x17 => xls ? 2 + b[i] * ((b[i + 1] & 1) + 1) : 2 + 2 * U16(b, i),
                0x18 => b[i] == 0x19 ? 13 : 5,
                0x19 => b[i] == 4 ? 5 + 2 * U16(b, i + 1) : 3,
                0x1C or 0x1D => 1,
                0x1E => 2,
                0x1F => 8,
                0x20 => xls ? 7 : 14,
                0x21 => 2,
                0x22 => 3,
                0x23 => 4,
                0x24 or 0x2A or 0x2C => xls ? 4 : 6,
                0x25 or 0x2B or 0x2D => xls ? 8 : 12,
                0x26 or 0x27 or 0x28 => 6,
                0x29 => 2,
                0x39 => 6,
                0x3A or 0x3C => xls ? 6 : 8,
                0x3B or 0x3D => xls ? 10 : 14,
                _ => throw new InvalidDataException($"token {p:X2} at {start}"),
            };
            if (i > b.Length)
                throw new InvalidDataException($"token {p:X2} at {start} is cut short");
            tokens.Add(new Token(kind, cls, start, i));
        }
        return tokens;
    }

    /// <summary>A formula's bytes with those that mean nothing set to zero: Excel leaves in them what stood there before.</summary>
    public static (byte[] Tokens, byte[] Extra) Plain(ReadOnlySpan<byte> bytes, ReadOnlySpan<byte> extraBytes, TokenFormat format)
    {
        var xls = format == TokenFormat.Xls;
        var (tokens, extra) = (bytes.ToArray(), extraBytes.ToArray());
        var x = 0;
        foreach (var token in Read(tokens, format))
        {
            var data = tokens.AsSpan(token.Start + 1, token.End - token.Start - 1);
            switch (token.Kind)
            {
                case 0x19 when data[0] is 0x01 or 0x10:
                    data[1..].Clear();
                    break;
                case 0x20:
                    data.Clear();
                    Array(extra, ref x, xls);
                    break;
                case 0x26:
                    data[..4].Clear();
                    x += xls ? x + 2 <= extra.Length ? 2 + 8 * U16(extra, x) : 0 : x + 4 <= extra.Length ? 4 + 16 * I32(extra, x) : 0;
                    break;
                case 0x27:
                    data[1..4].Clear();
                    break;
                case 0x28:
                    data[..4].Clear();
                    break;
                case 0x2A or 0x2B:
                    data.Clear();
                    break;
                case 0x3C or 0x3D:
                    data[2..].Clear();
                    break;
            }
        }
        return (tokens, extra);

        static void Array(byte[] extra, ref int x, bool xls)
        {
            if (x + (xls ? 3 : 8) > extra.Length)
                return;
            var items = xls ? (extra[x] + 1L) * (U16(extra, x + 1) + 1) : (long)I32(extra, x) * I32(extra, x + 4);
            x += xls ? 3 : 8;
            for (; items > 0 && x < extra.Length; items--)
            {
                var kind = extra[x++];
                if (xls)
                {
                    if (kind == 0x02)
                        x += 3 + U16(extra, x) * ((extra[x + 2] & 1) + 1);
                    else
                    {
                        if (kind != 0x01)
                            extra.AsSpan(kind == 0 ? x : x + 1, kind == 0 ? 8 : 7).Clear();
                        x += 8;
                    }
                }
                else if (kind == 0x01)
                    x += 2 + 2 * U16(extra, x);
                else if (kind == 0x04)
                {
                    extra.AsSpan(x + 1, 3).Clear();
                    x += 4;
                }
                else
                    x += kind == 0x00 ? 8 : 1;
            }
        }
    }

    /// <summary>
    /// The formula's tokens as text. With the cell a formula stands for, coordinates kept as distances from it (in
    /// names, shared formulas, rules) are shown as the cells they reach, "n:" before those of tokens that hold only such.
    /// </summary>
    public static string Text(ReadOnlySpan<byte> bytes, ReadOnlySpan<byte> extra, TokenFormat format, FileNames names, (int Row, int Column)? from = null)
    {
        var xls = format == TokenFormat.Xls;
        var text = new StringBuilder();
        foreach (var token in Read(bytes, format))
        {
            if (text.Length > 0)
                text.Append(' ');
            var d = bytes[(token.Start + 1)..token.End];
            var cls = token.Class switch { 1 => ".r", 2 => ".v", 3 => ".a", _ => "" };
            text.Append(token.Kind switch
            {
                >= 0x03 and <= 0x16 => Operators[token.Kind - 3],
                0x01 => "exp",
                0x02 => "table",
                0x17 => "\"" + (xls ? (d[1] & 1) != 0 ? Encoding.Unicode.GetString(d[2..]) : Encoding.Latin1.GetString(d[2..]) : Encoding.Unicode.GetString(d[2..])) + "\"",
                0x18 when d[0] == 0x19 => $"list({Place(U16(d, 1))} id{(uint)I32(d, 5)} 0x{U16(d, 3):x4} {U16(d, 9)}-{U16(d, 11)})",
                0x18 => "ext" + d[0].ToString("x2"),
                0x19 => Attribute(d),
                0x1C => "err" + d[0].ToString("x2"),
                0x1D => "bool" + d[0],
                0x1E => "i" + U16(d, 0),
                0x1F => "n" + BinaryPrimitives.ReadDoubleLittleEndian(d).ToString("R", CultureInfo.InvariantCulture),
                0x20 => "arr",
                0x21 => "F" + Function(U16(d, 0)),
                0x22 => "V" + (U16(d, 1) == 0xFF ? "@" : (U16(d, 1) & 0x8000) != 0 ? "cmd" + (U16(d, 1) & 0x7FFF) : Function(U16(d, 1))) + "/" + d[0],
                0x23 => "N<" + Own(I32(d, 0)) + ">",
                0x24 => Cell(d, 0, null),
                0x25 => Area(d, 0, null),
                0x26 => "memarea" + U16(d, 4),
                0x27 => "memerr" + d[0].ToString("x2") + "," + U16(d, 4),
                0x28 => "memno" + U16(d, 4),
                0x29 => "memfunc" + U16(d, 0),
                0x2A => "referr",
                0x2B => "areaerr",
                0x2C => "n:" + Cell(d, 0, from ?? (0, 0)),
                0x2D => "n:" + Area(d, 0, from ?? (0, 0)),
                0x39 => "X(" + Named(U16(d, 0), I32(d, 2)) + ")",
                0x3A => Place(U16(d, 0)) + Cell(d, 2, from),
                0x3B => Place(U16(d, 0)) + Area(d, 2, from),
                0x3C => Place(U16(d, 0)) + "referr",
                0x3D => Place(U16(d, 0)) + "areaerr",
                _ => "?",
            }).Append(cls);
        }
        if (extra.Length > 0)
            text.Append(" | ").Append(Convert.ToHexStringLower(extra));
        return text.ToString();

        string Function(int number) => (xls ? FreeSlate.Xlsx.Xls.FunctionTable.Of(number)?.Name : FreeSlate.Xlsx.Xlsb.Functions.Name(number, false)) ?? number.ToString(CultureInfo.InvariantCulture);

        string Own(int index) => index < 1 || index > names.Names.Count ? "?" + index
            : names.Names[index - 1].Name + (names.Names[index - 1].Scope is >= 0 and var scope ? "@" + scope : "");

        string Named(int place, int index)
        {
            if (place >= names.Places.Count || names.Places[place].Link >= names.Links.Count)
                return "?" + place + "#" + index;
            var link = names.Links[names.Places[place].Link];
            if (link.Kind == FileNames.Kind.Own)
                return Own(index);
            var name = index >= 1 && index <= link.Names.Count ? link.Names[index - 1] : ("?" + index, -1);
            // This Excel writes the names of the former add-in's functions in German.
            return link.Kind == FileNames.Kind.AddIn ? "add-in " + Culture.DeDE.EnglishFunction(name.Item1) : $"[{link.Number}]{name.Item1}" + (name.Item2 >= 0 ? "@" + name.Item2 : "");
        }

        string Place(int index)
        {
            if (index >= names.Places.Count)
                return "?" + index + "!";
            var (link, first, last) = names.Places[index];
            var known = link < names.Links.Count ? names.Links[link] : null;
            var sheets = known is { Kind: FileNames.Kind.Own } ? names.Sheets : known?.Sheets ?? [];
            var book = known?.Kind switch { FileNames.Kind.Own => "", FileNames.Kind.Other => $"[{known.Number}]", FileNames.Kind.AddIn => "add-in ", FileNames.Kind.Same => "same ", _ => "? " };
            return book + (first == last ? Sheet(first) : Sheet(first) + ":" + Sheet(last)) + "!";

            string Sheet(int number) => number >= 0 && number < sheets.Count ? sheets[number] : number.ToString(CultureInfo.InvariantCulture);
        }

        string Cell(ReadOnlySpan<byte> d, int at, (int, int)? from) => xls ? Coordinates(U16(d, at), U16(d, at + 2), from) : Coordinates(I32(d, at), U16(d, at + 4), from);

        string Area(ReadOnlySpan<byte> d, int at, (int, int)? from) => xls
            ? Coordinates(U16(d, at), U16(d, at + 4), from) + ":" + Coordinates(U16(d, at + 2), U16(d, at + 6), from)
            : Coordinates(I32(d, at), U16(d, at + 8), from) + ":" + Coordinates(I32(d, at + 4), U16(d, at + 10), from);

        string Coordinates(int row, int column, (int Row, int Column)? from)
        {
            var (rowRelative, columnRelative) = ((column & 0x8000) != 0, (column & 0x4000) != 0);
            column &= xls ? 0xFF : 0x3FFF;
            var (rows, columns) = xls ? (0x10000, 0x100) : (0x100000, 0x4000);
            if (from is { } cell)
                (row, column) = (rowRelative ? (row + cell.Row) % rows : row, columnRelative ? (column + cell.Column) % columns : column);
            return (columnRelative ? "" : "$") + CellRef.ColumnName(column) + (rowRelative ? "" : "$") + (row + 1).ToString(CultureInfo.InvariantCulture);
        }

        static string Attribute(ReadOnlySpan<byte> d)
        {
            var value = U16(d, 1);
            switch (d[0])
            {
                case 0x01: return "semi";
                case 0x02: return $"if({value})";
                case 0x04:
                    var jumps = new List<int>();
                    for (var i = 0; i <= value; i++)
                        jumps.Add(U16(d, 3 + 2 * i));
                    return $"choose({string.Join(", ", jumps)})";
                case 0x08: return $"goto({value})";
                case 0x10: return "sum";
                case 0x40 or 0x41: return $"sp{(d[0] == 0x41 ? "semi" : "")}({d[1]},{d[2]})";
                case 0x80: return $"iferr({value})";
                default: return $"attr{d[0]:x2}";
            }
        }
    }
}
