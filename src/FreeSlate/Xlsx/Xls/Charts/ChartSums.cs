using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Newer versions of Excel say the looks of a chart twice: in the records of Excel 97 and as markup beside them, with a sum
/// over those records ([MS-XLS] 2.4.258, 2.4.325; the sum is that of [MS-OSHARED] 2.4.3). A program that knows only the records
/// may change them; where the sum does not fit them any more, Excel goes by the records.
/// </summary>
/// <remarks>
/// Excel does not fit its own documentation everywhere; measured with 1,200 texts and 900 lines and areas of charts it had
/// written: a line that is not drawn counts as pattern 255 with a width of 0, and so does one the file has no record of; the
/// sign for a regular font, that for a bold and that for an underlined one stay 0. Colors that are not in the workbook's
/// palette never fit, and Excel does show such charts by their older records.
/// </remarks>
static class ChartSums
{
    static readonly uint[] steps = Steps();

    static uint[] Steps()
    {
        var steps = new uint[256];
        for (var i = 0u; i < 256; i++)
        {
            var value = i << 24;
            for (var bit = 0; bit < 8; bit++)
                value = (value & 0x80000000) != 0 ? value << 1 ^ 0xAF : value << 1;
            steps[i] = value & 0xFFFF;
        }
        return steps;
    }

    /// <summary>The sum of [MS-OSHARED] 2.4.3 (MsoCrc32Compute) over some bytes.</summary>
    public static uint Sum(ReadOnlySpan<byte> bytes)
    {
        var sum = 0u;
        foreach (var b in bytes)
            sum = sum << 8 ^ steps[sum >> 24 ^ b];
        return sum;
    }

    /// <summary>Whether the markup of a line and of what it goes around was made from these records.</summary>
    /// <param name="area">The area, or null for a line alone.</param>
    public static bool Fits(ChartNode stream, ChartNode? line, ChartNode? area)
    {
        Span<byte> bytes = stackalloc byte[17];
        if (line == null || line.U16(4) == 5)
            (bytes[0], bytes[1]) = (line == null ? (byte)0x4D : (byte)line.U16(10), 0xFF);
        else
            (bytes[0], bytes[1]) = ((byte)line.U16(10), (byte)line.U16(4));
        bytes[2] = line == null ? (byte)0 : (byte)(line.I16(6) + 1);
        bytes[3] = line != null && line.Bit(8, 0) ? (byte)1 : (byte)0;
        BinaryPrimitives.WriteInt32LittleEndian(bytes[4..], line?.I32(0) ?? 0);
        var length = 8;
        if (area != null && !area.Bit(10, 0))
        {
            BinaryPrimitives.WriteInt32LittleEndian(bytes[8..], area.I32(0));
            BinaryPrimitives.WriteInt32LittleEndian(bytes[12..], area.I32(4));
            bytes[16] = (byte)area.U16(8);
            length = 17;
        }
        return Sum(bytes[..length]) == (uint)stream.I32(16);
    }

    /// <summary>Whether the markup of a text's look was made from this font, its color and the way the text stands.</summary>
    /// <param name="color">The color of the font by the workbook's palette: red, green, blue.</param>
    /// <param name="along">How the text stands along its line, and across it.</param>
    public static bool Fits(ChartNode stream, XlsFont font, uint color, int rotation, bool clear, int along, int across, int reading)
    {
        var name = Encoding.Unicode.GetBytes(font.Name);
        var bytes = new byte[name.Length + 34];
        name.CopyTo(bytes, 0);
        var rest = bytes.AsSpan(name.Length);
        BinaryPrimitives.WriteInt32LittleEndian(rest, font.Height);
        rest[4] = (byte)((font.Italic ? 2 : 0) | (font.Outline ? 8 : 0) | (font.Shadow ? 16 : 0) | (font.Condense ? 32 : 0) | (font.Extend ? 64 : 0) | (font.Strike ? 128 : 0));
        BinaryPrimitives.WriteUInt16LittleEndian(rest[8..], (ushort)font.Weight);
        BinaryPrimitives.WriteUInt16LittleEndian(rest[10..], (ushort)font.Script);
        (rest[12], rest[13], rest[14]) = ((byte)font.Underline, (byte)font.Family, (byte)font.Charset);
        (rest[16], rest[17], rest[18]) = ((byte)(color >> 16), (byte)(color >> 8), (byte)color);
        BinaryPrimitives.WriteInt32LittleEndian(rest[20..], clear ? 0x10D : 0x20D);
        (rest[24], rest[25], rest[29], rest[33]) = ((byte)rotation, (byte)along, (byte)across, (byte)reading);
        if (Sum(bytes) == (uint)stream.I32(12))
            return true;
        // The direction a text is read in is left out by some versions (seen in one file).
        rest[33] = 0;
        return reading != 0 && Sum(bytes) == (uint)stream.I32(12);
    }
}
