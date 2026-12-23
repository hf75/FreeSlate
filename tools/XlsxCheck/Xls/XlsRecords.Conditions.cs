using System.Buffers.Binary;
using System.Text;
using FreeSlate.Xlsx;

namespace XlsxCheck.Xls;

// The records of conditional formats: found by the cells they are for, as each writer has an order of its own, with what
// Excel leaves to chance left out.
sealed partial class XlsRecords
{
    /// <summary>The conditional formats of a sheet: what is said of the cells (CondFmt), each rule (Cf, Cf12) and what later versions know of it (CfEx).</summary>
    IEnumerable<Fact> Conditions(List<Entry> records)
    {
        var blocks = new Dictionary<int, string>();
        var (cells, place) = ("", 0);
        var more = new Dictionary<string, int>();
        foreach (var (type, data) in records)
        {
            switch (type)
            {
                case 0x01B0 or 0x0879:
                    {
                        var at = type == 0x01B0 ? 0 : 12;
                        cells = string.Join(' ', Enumerable.Range(0, U16(data, at + 12)).Select(i => Cells(data, at + 14 + 8 * i)));
                        place = 0;
                        blocks[U16(data, at + 2) >> 1] = cells;
                        yield return new Fact(type == 0x01B0 ? "CondFmt" : "CondFmt12", cells, $"{U16(data, at)} rules{((U16(data, at + 2) & 1) != 0 ? ", busy" : "")}, within {Cells(data, at + 4)}");
                        break;
                    }
                case 0x01B1:
                    {
                        var at = 6;
                        var format = Dxfn(data, ref at);
                        yield return new Fact("Cf", cells + " #" + place++, $"{data[0]} {data[1]} {Two(data, ref at, U16(data, 2), U16(data, 4))} {format}");
                        break;
                    }
                case 0x087A:
                    {
                        // A rule of its own, or one of the block the record before names.
                        var number = more[cells] = more.GetValueOrDefault(cells) + 1;
                        var at = 18;
                        var format = Dxfn12(data, ref at);
                        var formulas = Two(data, ref at, U16(data, 14), U16(data, 16));
                        var active = U16(data, at);
                        at += 2 + active;
                        // Behind each threshold of an icon stand four bytes the format has no use for.
                        if (data[12] == 6)
                        {
                            for (int i = 0, item = at + 6 + 16 + 6; i < data[at + 6 + 16 + 3] && item + 3 < data.Length; i++)
                            {
                                item += data[item] is 2 or 3 || U16(data, item + 1) > 0 ? 3 + U16(data, item + 1) : 3 + 8;
                                data.AsSpan(Math.Min(data.Length, item + 1), Math.Min(4, Math.Max(0, data.Length - item - 1))).Clear();
                                item += 5;
                            }
                        }
                        yield return new Fact("Cf12", cells + " ~" + number, $"{data[12]} {data[13]} {formulas} active {active} {data[at]:X} priority {U16(data, at + 1)} kind {U16(data, at + 3)} {format} {Convert.ToHexString(data.AsSpan(at + 6))}");
                        break;
                    }
                case 0x087B:
                    {
                        cells = blocks.GetValueOrDefault(U16(data, 16)) ?? "?";
                        if (data[12] != 0)
                            break;
                        var at = 26;
                        var format = data[25] != 0 ? Dxfn12(data, ref at) : "";
                        yield return new Fact("CfEx", cells + " #" + U16(data, 18), $"{data[20]} kind {data[21]} priority {U16(data, 22)} {data[24]:X} {format} {Convert.ToHexString(data.AsSpan(at))}");
                        break;
                    }
            }
        }
    }

    static string Cells(byte[] data, int at) => new RangeRef(U16(data, at), U16(data, at + 4), U16(data, at + 2), U16(data, at + 6)).ToString();

    /// <summary>Two formulas behind each other, whose lengths stand before.</summary>
    string Two(byte[] data, ref int at, int first, int second)
    {
        var text = "";
        foreach (var length in (ReadOnlySpan<int>)[first, second])
        {
            text += "[" + (length == 0 ? "" : Formula([(byte)length, (byte)(length >> 8), .. data.AsSpan(at, Math.Min(length, data.Length - at))], 0, (0, 0))) + "]";
            at += length;
        }
        return text;
    }

    /// <summary>A differential format of later versions ([MS-XLS] 2.5.99 DXFN12).</summary>
    static string Dxfn12(byte[] data, ref int at)
    {
        var size = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(at));
        at += 4;
        if (size == 0)
        {
            at += 2;
            return "{}";
        }
        var end = at + size;
        var plain = Dxfn(data, ref at);
        var text = plain + (at < end ? " later " + Convert.ToHexString(data.AsSpan(at, end - at)) : "");
        at = end;
        return text;
    }

    /// <summary>A differential format of Excel 97 ([MS-XLS] 2.5.95 DXFN): what is set of it, without the bytes that say nothing.</summary>
    static string Dxfn(byte[] data, ref int at)
    {
        var (flags, kind) = (BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at)), U16(data, at + 4));
        var text = new StringBuilder("{").Append(flags.ToString("X8")).Append(' ').Append(kind.ToString("X"));
        at += 6;
        string Take(ref int at, int length)
        {
            var hex = Convert.ToHexString(data.AsSpan(at, length));
            at += length;
            return hex;
        }
        if ((flags & 1u << 25) != 0)
        {
            if ((kind & 1) != 0)
                text.Append(" number ").Append(Take(ref at, U16(data, at)));
            else
            {
                text.Append(" number ").Append(data[at + 1]);
                at += 2;
            }
        }
        if ((flags & 1u << 26) != 0)
        {
            // The characters behind the name's end, and eight bytes the format has no use for.
            var font = data.AsSpan(at, 118).ToArray();
            font.AsSpan((font[0] == 0 ? 1 : Math.Min(64, 2 + font[0] * ((font[1] & 1) + 1)))..64).Clear();
            font.AsSpan(84, 4).Clear();
            font.AsSpan(104, 4).Clear();
            text.Append(" font ").Append(font[0] == 0 ? "" : Convert.ToHexString(font.AsSpan(0, 64)).TrimEnd('0')).Append(' ').Append(Convert.ToHexString(font.AsSpan(64)));
            at += 118;
        }
        foreach (var (bit, name, length) in new[] { (27, "alignment", 8), (28, "border", 8), (29, "fill", 4), (30, "protection", 2) })
        {
            if ((flags & 1u << bit) != 0)
                text.Append(' ').Append(name).Append(' ').Append(Take(ref at, length));
        }
        return text.Append('}').ToString();
    }
}
