using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>Smaller things a sheet says of itself: ranges open for changes, phonetic guides, warnings not shown.</summary>
sealed partial class XlsxParts
{
    /// <summary>The checks of Excel's that a bit each turns off (measured; the last one is newer than the format's documentation).</summary>
    static readonly (int Bit, string Name)[] Checks =
    [
        (0x01, "evalError"), (0x02, "emptyCellReference"), (0x04, "numberStoredAsText"), (0x08, "formulaRange"), (0x10, "formula"),
        (0x20, "twoDigitTextYear"), (0x40, "unlockedFormula"), (0x80, "listDataValidation"), (0x100, "calculatedColumn"),
    ];

    const int MisleadingFormat = 0x200;

    /// <summary>
    /// A security descriptor in the words of the security descriptor definition language: whose it is and who may do what
    /// ([MS-DTYP] 2.4.6 and 2.5.1); null for one that is damaged.
    /// </summary>
    static string? Rights(byte[] descriptor)
    {
        var data = descriptor.AsSpan();
        if (data.Length < 20)
            return null;
        var text = new StringBuilder();
        foreach (var (letter, at) in new[] { ('O', 4), ('G', 8) })
        {
            if (BinaryPrimitives.ReadUInt32LittleEndian(data[at..]) is var place and not 0)
            {
                if (Account(descriptor, place) is not { } account)
                    return null;
                text.Append(letter).Append(':').Append(account);
            }
        }
        if (BinaryPrimitives.ReadUInt32LittleEndian(data[16..]) is var list and not 0)
        {
            if (list + 8 > data.Length)
                return null;
            text.Append("D:");
            var count = BinaryPrimitives.ReadUInt16LittleEndian(data[(int)(list + 4)..]);
            var next = (int)list + 8;
            for (var i = 0; i < count; i++)
            {
                // An entry: whether it allows or denies, its flags, its size, the rights, the account.
                if (next + 8 > data.Length || data[next] > 1 || BinaryPrimitives.ReadUInt16LittleEndian(data[(next + 2)..]) is var size && (size < 16 || next + size > data.Length)
                    || Account(descriptor, (uint)next + 8) is not { } account)
                    return null;
                var rights = BinaryPrimitives.ReadUInt32LittleEndian(data[(next + 4)..]);
                text.Append('(').Append(data[next] == 0 ? 'A' : 'D').Append(";;")
                    .Append(rights == 1 ? "CC" : "0x" + rights.ToString("x", CultureInfo.InvariantCulture)).Append(";;;").Append(account).Append(')');
                next += size;
            }
        }
        return text.ToString();
    }

    /// <summary>An account's number in a security descriptor (S-1-5-21-…); WD for everyone.</summary>
    static string? Account(byte[] data, uint place)
    {
        if (place + 8 > data.Length || place + 8 + data[place + 1] * 4 > data.Length)
            return null;
        var at = (int)place;
        var authority = 0L;
        for (var i = 2; i < 8; i++)
            authority = authority << 8 | data[at + i];
        var text = new StringBuilder("S-").Append(data[at]).Append('-').Append(authority);
        for (var i = 0; i < data[at + 1]; i++)
            text.Append('-').Append(BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at + 8 + 4 * i)));
        return text.ToString() is var account && account == "S-1-1-0" ? "WD" : account;
    }

    sealed partial class XlsxSheet
    {
        static string Ranges(List<(int Row1, int Column1, int Row2, int Column2)> ranges) =>
            string.Join(" ", ranges.Select(r => Range(r.Row1, r.Column1, r.Row2, r.Column2)));

        void ProtectedRanges(XmlOut markup)
        {
            if (sheet.ProtectedRanges.Count == 0)
                return;
            markup.Raw("<protectedRanges>");
            foreach (var (name, hash, rights, ranges) in sheet.ProtectedRanges)
            {
                markup.Raw("<protectedRange");
                if (hash != 0)
                    markup.Attribute("password", hash.ToString("X4", CultureInfo.InvariantCulture));
                markup.Raw(" sqref=\"").Raw(Ranges(ranges)).Raw("\" name=\"").Raw(XmlOut.Escape(Strings.XString.Encode(name), attribute: true)).Raw("\"");
                if (rights != null && Rights(rights) is { } words)
                    markup.Raw(" securityDescriptor=\"").Raw(XmlOut.Escape(words, attribute: true)).Raw("\"");
                markup.Raw("/>");
            }
            markup.Raw("</protectedRanges>");
        }

        void Phonetic(XmlOut markup)
        {
            if (sheet.Phonetic is not { } phonetic)
                return;
            markup.Raw("<phoneticPr");
            markup.Attribute("fontId", owner.styles.FontId(phonetic.Font));
            markup.Raw((phonetic.Flags & 3) switch
            {
                0 => " type=\"halfwidthKatakana\"",
                2 => " type=\"Hiragana\"",
                3 => " type=\"noConversion\"",
                _ => "",
            }).Raw((phonetic.Flags >> 2 & 3) switch
            {
                0 => " alignment=\"noControl\"",
                2 => " alignment=\"center\"",
                3 => " alignment=\"distributed\"",
                _ => "",
            }).Raw("/>");
        }

        void IgnoredErrors(XmlOut markup)
        {
            if (sheet.IgnoredErrors.Count == 0)
                return;
            markup.Raw("<ignoredErrors>");
            foreach (var (errors, ranges) in sheet.IgnoredErrors)
            {
                markup.Raw("<ignoredError sqref=\"").Raw(Ranges(ranges)).Raw("\"");
                foreach (var (bit, name) in Checks)
                {
                    if ((errors & bit) != 0)
                        markup.Raw(" ").Raw(name).Raw("=\"1\"");
                }
                if ((errors & MisleadingFormat) != 0)
                    markup.Raw(" xmlns:x16r3=\"http://schemas.microsoft.com/office/spreadsheetml/2018/08/main\" x16r3:misleadingFormat=\"1\"");
                markup.Raw("/>");
            }
            markup.Raw("</ignoredErrors>");
        }
    }
}
