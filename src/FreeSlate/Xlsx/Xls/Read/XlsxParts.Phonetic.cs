using System.Buffers.Binary;
using System.Text;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Xls;

// The text above a text that says how it is spoken.
sealed partial class XlsxParts
{
    static readonly string?[] PhoneticKinds = ["halfwidthKatakana", null, "Hiragana", "noConversion"], PhoneticAlignments = ["noControl", null, "center", "distributed"];

    /// <summary>The phonetic text of a text ([MS-XLS] 2.5.109 ExtRst): its parts, each above some of the characters, and how it is shown.</summary>
    void Phonetic(XmlOut markup, XlsString text)
    {
        // A mark and the length, the font and the look, how many parts and characters, the characters, the parts.
        var data = text.Phonetic.AsSpan();
        if (data.Length < 8)
            return;
        int U16(ReadOnlySpan<byte> bytes, int at) => at + 2 <= bytes.Length ? BinaryPrimitives.ReadUInt16LittleEndian(bytes[at..]) : 0;
        var (font, look, parts) = (U16(data, 4), U16(data, 6), U16(data, 8));
        var spoken = data.Length > 14 ? Encoding.Unicode.GetString(data.Slice(14, Math.Min(2 * U16(data, 12), data.Length - 14 & ~1))) : "";
        var places = data[Math.Min(data.Length, 14 + 2 * U16(data, 12))..];
        parts = Math.Min(parts, places.Length / 6);
        // No part is one above the whole text.
        if (parts == 0 && spoken.Length > 0 && text.Text.Length > 0)
            Part(0, text.Text.Length, spoken);
        for (var i = 0; i < parts; i++)
        {
            var (first, at, length) = (U16(places, 6 * i), U16(places, 6 * i + 2), U16(places, 6 * i + 4));
            first = Math.Min(first, spoken.Length);
            var last = i + 1 < parts ? Math.Clamp(U16(places, 6 * i + 6), first, spoken.Length) : spoken.Length;
            if (at + length <= text.Text.Length)
                Part(at, at + length, spoken[first..last]);
        }
        markup.Raw("<phoneticPr").Attribute("fontId", styles.FontId(font));
        if (PhoneticKinds[look & 3] is { } kind)
            markup.Raw(" type=\"" + kind + "\"");
        if (PhoneticAlignments[look >> 2 & 3] is { } alignment)
            markup.Raw(" alignment=\"" + alignment + "\"");
        markup.Raw("/>");

        void Part(int start, int end, string characters)
        {
            markup.Raw("<rPh").Attribute("sb", start).Attribute("eb", end).Raw(">");
            Text(markup, characters);
            markup.Raw("</rPh>");
        }
    }
}
