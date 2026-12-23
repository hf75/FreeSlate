using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>How a formula keeps the references that move with the cell it is calculated for.</summary>
enum FormulaPlace
{
    /// <summary>A cell's formula, an array formula: every coordinate as it is, the dollar signs a matter of display.</summary>
    Cell,

    /// <summary>A shared formula, a rule's formula: relative coordinates kept as distances from the cell (PtgRefN, PtgAreaN, PtgRef3d too).</summary>
    Shared,

    /// <summary>A defined name: relative coordinates of 3-D references kept as distances, written as seen from A1.</summary>
    Name,
}

/// <summary>
/// Turns the parsed formulas of binary workbooks ([MS-XLSB] 2.5.98.88 Rgce, with its RgbExtra) into the text an .xlsx
/// file holds: the tokens in reverse Polish order read onto a stack of texts, the parentheses and blanks as the tokens
/// for them say, references in A1 style, sheets and workbooks named as .xlsx files name them.
/// </summary>
static class FormulaReader
{
    const int MaxRow = (1 << 20) - 1, MaxColumn = (1 << 14) - 1;

    /// <summary>
    /// The text of a formula (without the equals sign) for the cell it stands in (row and column counted from zero:
    /// the cell that distances count from, A1 for names).
    /// </summary>
    /// <exception cref="InvalidDataException">The tokens are damaged.</exception>
    public static string Read(ReadOnlySpan<byte> rgce, ReadOnlySpan<byte> extra, Book book, int row, int column, FormulaPlace place)
    {
        var stack = new List<string>();
        var space = new StringBuilder();
        string openSpace = "", closeSpace = "";
        var x = new Fields(extra);
        var i = 0;
        while (i < rgce.Length)
        {
            var ptg = rgce[i++];
            if (ptg < 0x20)
            {
                switch (ptg)
                {
                    case 0x03: Binary("+"); break;
                    case 0x04: Binary("-"); break;
                    case 0x05: Binary("*"); break;
                    case 0x06: Binary("/"); break;
                    case 0x07: Binary("^"); break;
                    case 0x08: Binary("&"); break;
                    case 0x09: Binary("<"); break;
                    case 0x0A: Binary("<="); break;
                    case 0x0B: Binary("="); break;
                    case 0x0C: Binary(">="); break;
                    case 0x0D: Binary(">"); break;
                    case 0x0E: Binary("<>"); break;
                    case 0x0F: Binary(" "); break;
                    case 0x10: Binary(","); break;
                    case 0x11: Binary(":"); break;
                    case 0x12: Unary("+"); break;
                    case 0x13: Unary("-"); break;
                    case 0x14:
                        {
                            var a = Pop();
                            Push(a + Spaces() + "%");
                            break;
                        }
                    case 0x15:
                        {
                            var a = Pop();
                            Push(Spaces() + openSpace + "(" + a + closeSpace + ")");
                            (openSpace, closeSpace) = ("", "");
                            break;
                        }
                    case 0x16: Push(Spaces()); break;
                    case 0x17:
                        {
                            var count = U16(rgce, ref i);
                            var text = Characters(rgce, ref i, count);
                            Push(Spaces() + "\"" + text.Replace("\"", "\"\"") + "\"");
                            break;
                        }
                    case 0x18:
                        Extended(rgce, ref i, ref x);
                        break;
                    case 0x19:
                        Attribute(rgce, ref i);
                        break;
                    case 0x1C: Push(Spaces() + Error(Byte(rgce, ref i))); break;
                    case 0x1D: Push(Spaces() + (Byte(rgce, ref i) != 0 ? "TRUE" : "FALSE")); break;
                    case 0x1E: Push(Spaces() + U16(rgce, ref i).ToString(CultureInfo.InvariantCulture)); break;
                    case 0x1F: Push(Spaces() + Number(F64(rgce, ref i))); break;
                    default: throw Damaged($"token 0x{ptg:X2}");
                }
                continue;
            }
            if (ptg >= 0x80)
                throw Damaged($"token 0x{ptg:X2}");
            switch (ptg & 0x1F)
            {
                case 0x00:
                    {
                        Skip(rgce, ref i, 14);
                        Push(Spaces() + ArrayText(ref x));
                        break;
                    }
                case 0x01:
                    {
                        var number = U16(rgce, ref i);
                        var name = Functions.Name(number, command: false) ?? throw Damaged($"function {number}");
                        var (least, most) = Functions.Arguments(number, command: false);
                        if (least != most)
                            throw Damaged($"function {name} of a fixed count");
                        Call(name, least);
                        break;
                    }
                case 0x02:
                    {
                        var count = Byte(rgce, ref i);
                        var tab = U16(rgce, ref i);
                        var command = (tab & 0x8000) != 0;
                        var number = tab & 0x7FFF;
                        if (number == Functions.ByName && !command)
                        {
                            if (count < 1 || count > stack.Count)
                                throw Damaged("a call by name");
                            var arguments = Take(count - 1);
                            var name = Pop();
                            var close = Close();
                            // Of a function of Excel's, the blanks before its name's token are those before its first argument (measured).
                            if (name.Length > 0 && name[0] is ' ' or '\n' && name.AsSpan().TrimStart(" \n").StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase))
                            {
                                var blanks = name[..name.IndexOf('_')];
                                name = name[blanks.Length..];
                                if (arguments.Length > 0)
                                    arguments[0] = blanks + arguments[0];
                                else
                                    close = blanks + close;
                            }
                            Push(Spaces() + Called(name) + "(" + string.Join(",", arguments) + close + ")");
                        }
                        else
                            Call(Functions.Name(number, command) ?? throw Damaged($"function {number}"), count);
                        break;
                    }
                case 0x03:
                    {
                        var index = U32(rgce, ref i);
                        Push(Spaces() + (book.Logged ? Told(ref x, placed: false) : NameText(index)));
                        break;
                    }
                case 0x04:
                    {
                        var (r, c, rr, cr) = Location(rgce, ref i, relative: false);
                        Push(Spaces() + Cell(r, c, rr, cr));
                        break;
                    }
                case 0x05:
                    {
                        var area = Area(rgce, ref i, relative: false);
                        Push(Spaces() + AreaText(area));
                        break;
                    }
                case 0x06:
                    {
                        Skip(rgce, ref i, 6);
                        // PtgExtraMem: the areas the expression after it is known to cover, which no text shows.
                        var count = x.Count(16);
                        x.Skip(count * 16);
                        break;
                    }
                case 0x07:
                case 0x08:
                    Skip(rgce, ref i, 6);
                    break;
                case 0x09:
                    Skip(rgce, ref i, 2);
                    break;
                case 0x0A:
                    Skip(rgce, ref i, 6);
                    Push(Spaces() + "#REF!");
                    break;
                case 0x0B:
                    Skip(rgce, ref i, 12);
                    Push(Spaces() + "#REF!");
                    break;
                case 0x0C:
                    {
                        var (r, c, rr, cr) = Location(rgce, ref i, relative: true);
                        Push(Spaces() + Cell(r, c, rr, cr));
                        break;
                    }
                case 0x0D:
                    {
                        var area = Area(rgce, ref i, relative: true);
                        Push(Spaces() + AreaText(area));
                        break;
                    }
                case 0x19:
                    {
                        var ixti = U16(rgce, ref i);
                        var index = U32(rgce, ref i);
                        Push(Spaces() + (book.Logged ? ToldElsewhere(ixti, ref x) : ExternalName(ixti, index)));
                        break;
                    }
                case 0x1A:
                    {
                        var ixti = U16(rgce, ref i);
                        var (r, c, rr, cr) = Location(rgce, ref i, relative: place != FormulaPlace.Cell);
                        Push(Spaces() + SheetsOf(ixti, ref x) + Cell(r, c, rr, cr));
                        break;
                    }
                case 0x1B:
                    {
                        var ixti = U16(rgce, ref i);
                        var area = Area(rgce, ref i, relative: place != FormulaPlace.Cell);
                        Push(Spaces() + SheetsOf(ixti, ref x) + AreaText(area));
                        break;
                    }
                case 0x1C:
                    {
                        var ixti = U16(rgce, ref i);
                        Skip(rgce, ref i, 6);
                        Push(Spaces() + Lost(ixti, ref x));
                        break;
                    }
                case 0x1D:
                    {
                        var ixti = U16(rgce, ref i);
                        Skip(rgce, ref i, 12);
                        Push(Spaces() + Lost(ixti, ref x));
                        break;
                    }
                default:
                    throw Damaged($"token 0x{ptg:X2}");
            }
        }
        if (stack.Count != 1)
            throw Damaged($"{stack.Count} expressions");
        return stack[0];

        void Push(string text)
        {
            if (stack.Count >= 4096)
                throw Damaged("too many operands");
            stack.Add(text);
        }

        string Pop()
        {
            if (stack.Count == 0)
                throw Damaged("an operator without operands");
            var top = stack[^1];
            stack.RemoveAt(stack.Count - 1);
            return top;
        }

        string[] Take(int count)
        {
            if (count > stack.Count)
                throw Damaged("a function without its arguments");
            var arguments = stack.GetRange(stack.Count - count, count).ToArray();
            stack.RemoveRange(stack.Count - count, count);
            return arguments;
        }

        // The blanks and line breaks the tokens before asked for in front of the next.
        string Spaces()
        {
            if (space.Length == 0)
                return "";
            var text = space.ToString();
            space.Clear();
            return text;
        }

        string Close()
        {
            var text = closeSpace;
            closeSpace = "";
            return text;
        }

        void Binary(string op)
        {
            var b = Pop();
            var a = Pop();
            Push(a + Spaces() + op + b);
        }

        void Unary(string op)
        {
            var a = Pop();
            Push(Spaces() + op + a);
        }

        void Call(string name, int count)
        {
            var arguments = Take(count);
            Push(Spaces() + name + "(" + string.Join(",", arguments) + Close() + ")");
        }

        void Attribute(ReadOnlySpan<byte> rgce, ref int i)
        {
            var flags = Byte(rgce, ref i);
            switch (flags)
            {
                case 0x01: // PtgAttrSemi: the formula is volatile
                case 0x02: // PtgAttrIf
                case 0x08: // PtgAttrGoTo
                case 0x20: // PtgAttrBaxcel
                case 0x21:
                case 0x80: // PtgAttrIfError
                    Skip(rgce, ref i, 2);
                    break;
                case 0x04:
                    {
                        var count = U16(rgce, ref i);
                        Skip(rgce, ref i, (count + 1) * 2);
                        break;
                    }
                case 0x10:
                    {
                        // PtgAttrSum: SUM of one argument.
                        Skip(rgce, ref i, 2);
                        var a = Pop();
                        Push(Spaces() + "SUM(" + a + Close() + ")");
                        break;
                    }
                case 0x40:
                case 0x41:
                    {
                        var type = Byte(rgce, ref i);
                        var count = Byte(rgce, ref i);
                        var text = new string(type is 1 or 3 or 5 ? '\n' : ' ', count);
                        if (type is 2 or 3)
                            openSpace += text;
                        else if (type is 4 or 5)
                            closeSpace += text;
                        else
                            space.Append(text);
                        break;
                    }
                default:
                    throw Damaged($"attribute 0x{flags:X2}");
            }
        }

        void Extended(ReadOnlySpan<byte> rgce, ref int i, ref Fields x)
        {
            var eptg = Byte(rgce, ref i);
            switch (eptg)
            {
                case 0x19:
                    {
                        var ixti = U16(rgce, ref i);
                        var flags = U16(rgce, ref i);
                        var list = U32(rgce, ref i);
                        var first = U16(rgce, ref i);
                        var last = U16(rgce, ref i);
                        Push(Spaces() + List(ixti, flags, list, first, last, ref x));
                        break;
                    }
                case 0x1D:
                    {
                        // A field or an item of a pivot cache.
                        var number = U32(rgce, ref i);
                        Push(Spaces() + (book.Named is { } named && number < named.Count ? named[(int)number] : "#REF!"));
                        break;
                    }
                default:
                    throw Damaged($"token 0x18 0x{eptg:X2}");
            }
        }

        string NameText(uint index)
        {
            if (index == 0 || index > book.Names.Count)
                return "#NAME?";
            var name = book.Names[(int)index - 1];
            if (name.Scope >= 0 && name.Scope != book.Sheet && name.Scope < book.Sheets.Count)
                return Culture.EnUS.SheetName(book.Sheets[name.Scope]) + "!" + name.Name;
            return name.Name;
        }

        string ExternalName(int ixti, uint index)
        {
            if (ixti >= book.Xtis.Count || book.Xtis[ixti].Link >= book.Links.Count)
                return "#REF!";
            var xti = book.Xtis[ixti];
            var link = book.Links[xti.Link];
            if (link.Kind == LinkKind.Same && index > 0 && index <= link.Names.Count)
                return "!" + link.Names[(int)index - 1].Name;
            if (link.Kind is LinkKind.Self or LinkKind.Same)
            {
                // One of this workbook's said with where it belongs: Sheet2!Rate, and [0]!Rate of the workbook itself.
                if (index == 0 || index > book.Names.Count)
                    return "#REF!";
                var own = book.Names[(int)index - 1];
                return (own.Scope >= 0 && own.Scope < book.Sheets.Count ? Culture.EnUS.SheetName(book.Sheets[own.Scope]) : "[0]") + "!" + own.Name;
            }
            if (index == 0 || index > link.Names.Count)
                return "#REF!";
            var name = link.Names[(int)index - 1];
            if (link.Kind != LinkKind.External)
                return name.Name;
            if (name.Sheet >= 0 && name.Sheet < link.Sheets.Count)
                return Culture.EnUS.SheetName("[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]" + link.Sheets[name.Sheet]) + "!" + name.Name;
            return "[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]!" + name.Name;
        }

        // Lost cells of a sheet; of a sheet that is lost too, Excel writes the mark once.
        string Lost(int ixti, ref Fields x) => SheetsOf(ixti, ref x) is var sheet && sheet == "#REF!" ? sheet : sheet + "#REF!";

        // The sheets before a reference: by the table of the file, or in a history by what stands behind the formula.
        string SheetsOf(int ixti, ref Fields x)
        {
            if (!book.Logged)
                return Prefix(ixti);
            var own = Here(ref x);
            var first = Told(ref x, null);
            var last = Told(ref x, first);
            if (first == null || last == null)
                return "#REF!";
            return first.Length == 0 ? "!" : own ? Between("", first, last)
                : ixti < book.Xtis.Count && book.Xtis[ixti].Link < book.Links.Count && book.Links[book.Xtis[ixti].Link] is { Kind: LinkKind.External } link
                    ? Between("[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]", first, last) : "#REF!";

            // One sheet: by its identifier or its name, the one before once more, one that is gone, the one the formula is used on.
            string? Told(ref Fields x, string? before) => x.U8() switch
            {
                0 => book.SheetIds.IndexOf(x.U16()) is >= 0 and var at ? book.Sheets[at] : null,
                1 => Short(ref x),
                2 => before,
                4 => "",
                _ => null,
            };
        }

        // Whether what follows is about this workbook ("01 02") or one whose path stands there.
        bool Here(ref Fields x)
        {
            var (count, wide) = (x.U8(), x.U8());
            if (count == 1 && wide == 2)
                return true;
            Letters(ref x, count | wide << 8);
            return false;
        }

        // The number of a name's sheet, FFFF for the workbook's, which of Excel's own it is, and what it is called.
        string Told(ref Fields x, bool placed)
        {
            var scope = x.U16() is var sheet && sheet == 0xFFFF ? -1 : book.SheetIds.IndexOf(sheet);
            var name = Word(ref x);
            return scope >= 0 && (placed || scope != book.Sheet) ? Culture.EnUS.SheetName(book.Sheets[scope]) + "!" + name : placed ? "[0]!" + name : name;
        }

        string ToldElsewhere(int ixti, ref Fields x)
        {
            Here(ref x);
            if (x.U8() == 0)
                return Told(ref x, placed: true);
            var (sheet, name) = (Short(ref x), Word(ref x));
            var link = ixti < book.Xtis.Count && book.Xtis[ixti].Link < book.Links.Count ? book.Links[book.Xtis[ixti].Link] : null;
            if (link is not { Kind: LinkKind.External })
                return name;
            var number = "[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]";
            return (sheet.Length > 0 ? Culture.EnUS.SheetName(number + sheet) : number) + "!" + name;
        }

        static string Word(ref Fields x)
        {
            var own = x.U8();
            var name = Short(ref x);
            return own > 0 && own < Formulas.FormulaTables.BuiltIn.Length ? "_xlnm." + Formulas.FormulaTables.BuiltIn[own] + name : name;
        }

        // A text whose characters take one byte each where all of them can (XLUnicodeString).
        static string Short(ref Fields x) => Letters(ref x, x.U16());

        static string Letters(ref Fields x, int count) => (x.U8() & 1) != 0 ? x.Characters(count) : Encoding.Latin1.GetString(x.Bytes(count));

        // The sheets a 3-D reference names, with the exclamation mark.
        string Prefix(int ixti)
        {
            if (ixti >= book.Xtis.Count)
                return "#REF!";
            var xti = book.Xtis[ixti];
            if (xti.Link >= book.Links.Count)
                return "#REF!";
            var link = book.Links[xti.Link];
            var sheets = link.Kind == LinkKind.External ? link.Sheets : link.Kind == LinkKind.Self ? book.Sheets : null;
            // The sheet a name is used on, whichever it is: !A1.
            if (sheets == null)
                return link.Kind == LinkKind.Same ? "!" : "";
            if (xti.First < 0 || xti.First >= sheets.Count || xti.Last >= sheets.Count)
                return "#REF!";
            return Between(link.Kind == LinkKind.External ? "[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]" : "", sheets[xti.First], sheets[xti.Last < 0 ? xti.First : xti.Last]);
        }

        static string Between(string book1, string first, string last)
        {
            if (last == first)
                return Culture.EnUS.SheetName(book1 + first) + "!";
            var plain = Culture.EnUS.SheetName(first) == first && Culture.EnUS.SheetName(last) == last
                        && Culture.EnUS.SheetName(book1 + first) == book1 + first;
            return plain ? book1 + first + ":" + last + "!" : "'" + (book1 + first).Replace("'", "''") + ":" + last.Replace("'", "''") + "'!";
        }

        // A cell's coordinates with their relative flags, distances already added to the cell's.
        (int Row, int Column, bool RowRelative, bool ColumnRelative) Location(ReadOnlySpan<byte> rgce, ref int i, bool relative)
        {
            var r = (int)U32(rgce, ref i);
            var c = U16(rgce, ref i);
            var (cr, rr) = ((c & 0x4000) != 0, (c & 0x8000) != 0);
            var col = c & 0x3FFF;
            if (relative)
            {
                if (rr)
                    r = (r + row) & MaxRow;
                if (cr)
                    col = (col + column) & MaxColumn;
            }
            return (r & MaxRow, col, rr, cr);
        }

        (int R1, int C1, int R2, int C2, bool Rr1, bool Cr1, bool Rr2, bool Cr2) Area(ReadOnlySpan<byte> rgce, ref int i, bool relative)
        {
            var r1 = (int)U32(rgce, ref i);
            var r2 = (int)U32(rgce, ref i);
            var c1 = U16(rgce, ref i);
            var c2 = U16(rgce, ref i);
            var (cr1, rr1, cr2, rr2) = ((c1 & 0x4000) != 0, (c1 & 0x8000) != 0, (c2 & 0x4000) != 0, (c2 & 0x8000) != 0);
            int col1 = c1 & 0x3FFF, col2 = c2 & 0x3FFF;
            if (relative)
            {
                if (rr1)
                    r1 = (r1 + row) & MaxRow;
                if (rr2)
                    r2 = (r2 + row) & MaxRow;
                if (cr1)
                    col1 = (col1 + column) & MaxColumn;
                if (cr2)
                    col2 = (col2 + column) & MaxColumn;
            }
            return (r1 & MaxRow, col1, r2 & MaxRow, col2, rr1, cr1, rr2, cr2);
        }

        string AreaText((int R1, int C1, int R2, int C2, bool Rr1, bool Cr1, bool Rr2, bool Cr2) a)
        {
            if (a.R1 == 0 && a.R2 == MaxRow && !a.Rr1 && !a.Rr2)
                return ColumnText(a.C1, a.Cr1) + ":" + ColumnText(a.C2, a.Cr2);
            if (a.C1 == 0 && a.C2 == MaxColumn && !a.Cr1 && !a.Cr2)
                return RowText(a.R1, a.Rr1) + ":" + RowText(a.R2, a.Rr2);
            return Cell(a.R1, a.C1, a.Rr1, a.Cr1) + ":" + Cell(a.R2, a.C2, a.Rr2, a.Cr2);
        }

        string ArrayText(ref Fields x)
        {
            var rows = x.I32();
            var columns = x.I32();
            if (rows <= 0 || columns <= 0 || (long)rows * columns > x.Left)
                throw Damaged("an array");
            var text = new StringBuilder("{");
            for (var r = 0; r < rows; r++)
            {
                if (r > 0)
                    text.Append(';');
                for (var c = 0; c < columns; c++)
                {
                    if (c > 0)
                        text.Append(',');
                    switch (x.U8())
                    {
                        case 0x00:
                            text.Append(Number(x.F64()));
                            break;
                        case 0x01:
                            {
                                var count = x.U16();
                                text.Append('"').Append(x.Characters(count).Replace("\"", "\"\"")).Append('"');
                                break;
                            }
                        case 0x02:
                            text.Append(x.U8() != 0 ? "TRUE" : "FALSE");
                            break;
                        case 0x04:
                            text.Append(Error(x.U8()));
                            x.Skip(3);
                            break;
                        default:
                            throw Damaged("a value of an array");
                    }
                }
            }
            return text.Append('}').ToString();
        }

        string List(int ixti, int flags, uint list, int first, int last, ref Fields x)
        {
            var columns = flags & 3;
            var rows = (flags >> 2) & 0x1F;
            var bracketSpace = (flags & 0x80) != 0;
            var commaSpace = (flags & 0x100) != 0;
            var invalid = (flags & 0x1000) != 0;
            var nonresident = (flags & 0x2000) != 0;
            string table;
            string[]? names = null;
            if (nonresident && !invalid)
            {
                // PtgExtraList: the table of another workbook by its name, its columns by theirs, each behind a mark
                // whether another follows and one that is always 2.
                var hasColumns = x.U8() != 0;
                x.Skip(2);
                var count = x.U16();
                table = x.Characters(count);
                if (hasColumns)
                {
                    x.Skip(2);
                    names = new string[Math.Clamp((int)x.U8(), 1, 2)];
                    for (var k = 0; k < names.Length; k++)
                    {
                        x.Skip(3);
                        var length = x.U16();
                        names[k] = x.Characters(length);
                    }
                }
                var link = ixti < book.Xtis.Count && book.Xtis[ixti].Link < book.Links.Count ? book.Links[book.Xtis[ixti].Link] : null;
                table = link is { Kind: LinkKind.External } ? "[" + link.Number.ToString(CultureInfo.InvariantCulture) + "]!" + table : table;
            }
            else if (invalid || !book.Tables.TryGetValue(list, out var shape))
                return "#REF!";
            else
            {
                table = shape.Name;
                if (columns != 0 && (first >= shape.Columns.Length || last >= shape.Columns.Length))
                    return "#REF!";
                if (columns != 0)
                    names = columns == 1 ? [shape.Columns[first]] : [shape.Columns[first], shape.Columns[last]];
            }
            var items = new List<string>();
            switch (rows)
            {
                case 0x00: break;
                case 0x01: items.Add("[#All]"); break;
                case 0x02: items.Add("[#Headers]"); break;
                case 0x04: items.Add("[#Data]"); break;
                case 0x06: items.Add("[#Headers]"); items.Add("[#Data]"); break;
                case 0x08: items.Add("[#Totals]"); break;
                case 0x0C: items.Add("[#Data]"); items.Add("[#Totals]"); break;
                case 0x10: items.Add("[#This Row]"); break;
                default: throw Damaged("rows of a table");
            }
            var range = names is { Length: 2 };
            if (names != null)
                items.Add(range ? "[" + Escape(names[0]) + "]:[" + Escape(names[1]) + "]" : "[" + Escape(names[0]) + "]");
            // One item alone stands in the table's brackets themselves: Table1[#All], Table1[Amount]; a column whose name
            // begins or ends with a blank in brackets of its own, Table1[[Amount ]] (measured with 34 names).
            if (items.Count == 0)
                return table + "[]";
            if (items.Count == 1 && !range)
                return names is [var only] && (only.StartsWith(' ') || only.EndsWith(' ')) ? table + "[" + items[0] + "]" : table + items[0];
            var inner = string.Join(commaSpace ? ", " : ",", items);
            return table + (bracketSpace ? "[ " + inner + " ]" : "[" + inner + "]");
        }
    }

    /// <summary>A column's name in a structured reference: an apostrophe before each of [ ] # ' that it holds.</summary>
    static string Escape(string name)
    {
        if (name.AsSpan().IndexOfAny("[]#'") < 0)
            return name;
        var text = new StringBuilder(name.Length + 4);
        foreach (var c in name)
        {
            if (c is '[' or ']' or '#' or '\'')
                text.Append('\'');
            text.Append(c);
        }
        return text.ToString();
    }

    static string Cell(int row, int column, bool rowRelative, bool columnRelative) =>
        ColumnText(column, columnRelative) + RowText(row, rowRelative);

    static string ColumnText(int column, bool relative)
    {
        Span<char> letters = stackalloc char[4];
        var n = 0;
        for (var c = column + 1; c > 0; c = (c - 1) / 26)
            letters[n++] = (char)('A' + (c - 1) % 26);
        var text = new StringBuilder(5);
        if (!relative)
            text.Append('$');
        for (var k = n - 1; k >= 0; k--)
            text.Append(letters[k]);
        return text.ToString();
    }

    static string RowText(int row, bool relative) => (relative ? "" : "$") + (row + 1).ToString(CultureInfo.InvariantCulture);

    /// <summary>An error value's text by its code (BErr).</summary>
    public static string Error(int code) => code switch
    {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        0x2B => "#GETTING_DATA",
        _ => Array.IndexOf(CellErrors.All, (CellError)code) >= 0 ? ((CellError)code).Text() : "#N/A",
    };

    /// <summary>
    /// The name of a function that is called by name, as formulas in markup write it: one of Excel's newer ones without
    /// a mark where files give it none (ISO.CEILING, whose name here is _xlfn.ISO.CEILING), and somebody else's that has
    /// the name of one of Excel's marked as such (_xludf.SUM, of a German Excel that was told =SUM(1;2); measured).
    /// </summary>
    static string Called(string name)
    {
        var plain = Calc.Functions.Plain(name);
        if (!ReferenceEquals(plain, name))
            return Calc.Functions.Find(plain) != null && Formulas.TypedFormula.Stored(plain) == plain ? plain : name;
        return name.IndexOf('!') < 0 && (Calc.Functions.Find(name) != null || Functions.Number(name, command: false) >= 0) ? "_xludf." + name : name;
    }

    /// <summary>
    /// A number as formulas write it: the fewest digits that read back as the number, written out where that takes no
    /// more than twenty-one characters besides the sign (0.000000000000001), else with an exponent without leading zeros (1E-300).
    /// </summary>
    public static string Number(double value)
    {
        var text = value.ToString("R", CultureInfo.InvariantCulture);
        var e = text.IndexOf('E');
        if (e < 0)
            return text;
        if (value.ToString("0.####################", CultureInfo.InvariantCulture) is var plain && plain.Length <= (value < 0 ? 22 : 21) && double.Parse(plain, CultureInfo.InvariantCulture) == value)
            return plain;
        var digits = e + 2;
        while (digits < text.Length - 1 && text[digits] == '0')
            digits++;
        return text[..(e + 2)] + text[digits..];
    }

    static InvalidDataException Damaged(string what) => new($"A formula's tokens are damaged: {what}.");

    static byte Byte(ReadOnlySpan<byte> rgce, ref int i)
    {
        if (i >= rgce.Length)
            throw Damaged("cut short");
        return rgce[i++];
    }

    static ushort U16(ReadOnlySpan<byte> rgce, ref int i)
    {
        if (i + 2 > rgce.Length)
            throw Damaged("cut short");
        var value = BinaryPrimitives.ReadUInt16LittleEndian(rgce[i..]);
        i += 2;
        return value;
    }

    static uint U32(ReadOnlySpan<byte> rgce, ref int i)
    {
        if (i + 4 > rgce.Length)
            throw Damaged("cut short");
        var value = BinaryPrimitives.ReadUInt32LittleEndian(rgce[i..]);
        i += 4;
        return value;
    }

    static double F64(ReadOnlySpan<byte> rgce, ref int i)
    {
        if (i + 8 > rgce.Length)
            throw Damaged("cut short");
        var value = BinaryPrimitives.ReadDoubleLittleEndian(rgce[i..]);
        i += 8;
        return value;
    }

    static void Skip(ReadOnlySpan<byte> rgce, ref int i, int count)
    {
        if (i + count > rgce.Length)
            throw Damaged("cut short");
        i += count;
    }

    static string Characters(ReadOnlySpan<byte> rgce, ref int i, int count)
    {
        if (i + count * 2 > rgce.Length)
            throw Damaged("cut short");
        var text = Wide.Read(rgce.Slice(i, count * 2));
        i += count * 2;
        return text;
    }
}
