using System.IO.Compression;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Xls;

// The theme of the workbook an .xls file becomes: the one its THEME record holds, or the one Excel takes without it.
sealed partial class XlsxParts
{
    /// <summary>The THEME record's version where it stands for the theme of Excel 2007 and 2010, which it then does not hold.</summary>
    const uint Theme2007 = 124226;

    /// <summary>
    /// The theme part of a workbook. A record without a theme names that of Excel 2007 (measured: Cambria, Calibri and
    /// the colors around 4F81BD); a file without the record, as every one older than Excel 2007, is given the theme
    /// Excel begins with today, that of 2023 (Aptos and the colors around 156082).
    /// </summary>
    static byte[] ThemeOf(XlsBook book) =>
        book.Theme is { } theme && ThemePart(theme) is { } part ? part
        : book.ThemeVersion == Theme2007 && book.Theme == null
            ? Theme("Cambria", "Calibri", 0x1F497D, 0xEEECE1, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6, 0xF79646, 0x0000FF, 0x800080)
            : Theme("Aptos Display", "Aptos Narrow", 0x0E2841, 0xE8E8E8, 0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E, 0x467886, 0x96607D);

    /// <summary>A theme part with the fonts and colors given, else that of a new workbook.</summary>
    static byte[] Theme(string heading, string body, params uint[] colors)
    {
        var markup = new StringBuilder(XmlOut.Declaration).Append(Workbook.BlankTheme);
        markup.Replace("\"Calibri Light\"", "\"" + heading + "\"").Replace("\"Calibri\"", "\"" + body + "\"");
        string[] names = ["dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
        for (var i = 0; i < names.Length; i++)
        {
            var before = $"<a:{names[i]}><a:srgbClr val=\"";
            var text = markup.ToString();
            var at = text.IndexOf(before, StringComparison.Ordinal) + before.Length;
            markup.Remove(at, 6).Insert(at, colors[i].ToString("X6", System.Globalization.CultureInfo.InvariantCulture));
        }
        return Encoding.UTF8.GetBytes(markup.ToString());
    }

    /// <summary>The names of a theme's fonts for headings and for body text.</summary>
    static (string Major, string Minor) ThemeFonts(byte[] theme)
    {
        var (major, minor) = ("Aptos Display", "Aptos Narrow");
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(theme), new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null });
            var heading = false;
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element)
                    continue;
                if (reader.LocalName is "majorFont" or "minorFont")
                    heading = reader.LocalName == "majorFont";
                else if (reader.LocalName == "latin" && reader.GetAttribute("typeface") is { Length: > 0 } name && !name.StartsWith('+'))
                {
                    if (!heading)
                        return (major, name);
                    major = name;
                }
                else if (reader.LocalName == "fmtScheme")
                    break;
            }
        }
        catch (XmlException)
        {
        }
        return (major, minor);
    }

    /// <summary>The theme part out of the THEME record's data: a package with the theme (theme/theme/theme1.xml) in it.</summary>
    static byte[]? ThemePart(byte[] data)
    {
        try
        {
            using var archive = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read);
            // The theme itself (theme/theme/theme1.xml), not the manager part or the relationships beside it.
            var entry = archive.Entries.FirstOrDefault(e => Path.GetFileName(e.FullName).StartsWith("theme", StringComparison.OrdinalIgnoreCase)
                                                            && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                                                            && !e.FullName.Contains("_rels", StringComparison.Ordinal)
                                                            && !Path.GetFileName(e.FullName).StartsWith("themeManager", StringComparison.OrdinalIgnoreCase));
            if (entry == null || entry.Length > 16 << 20)
                return null;
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            return copy.ToArray();
        }
        catch (InvalidDataException)
        {
        }
        return null;
    }
}
