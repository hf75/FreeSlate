using System.IO.Compression;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The packages Excel keeps parts of a chart in that have no record: the looks of its side wall, the names of its colors,
/// a theme of its own. Each is a zip file with one part of markup and what leads to it, as Excel 16 writes them.
/// </summary>
static class ChartPackage
{
    const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", Relations = "http://schemas.openxmlformats.org/package/2006/relationships",
        Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", Theme = "application/vnd.openxmlformats-officedocument.";

    /// <summary>The package of an element of a chart.</summary>
    /// <param name="markup">The element as a document of its own.</param>
    public static byte[] Of(byte[] markup) => Pack(
        ("[Content_Types].xml", Types(("/chartLegacyPb.xml", "application/vnd.ms-office.chartlegacypb+xml"))),
        ("_rels/.rels", Leads("http://schemas.microsoft.com/office/2006/relationships/chartLegacyPb", "chartLegacyPb.xml")),
        ("chartLegacyPb.xml", markup));

    /// <summary>The package of a theme that a chart has instead of the workbook's.</summary>
    /// <param name="markup">The part of the theme (a:themeOverride).</param>
    public static byte[] OfTheme(byte[] markup) => Pack(
        ("[Content_Types].xml", Types(("/theme/theme/themeManager.xml", Theme + "themeManager+xml"), ("/theme/theme/themeOverride1.xml", Theme + "themeOverride+xml"))),
        ("_rels/.rels", Leads(Office + "officeDocument", "theme/theme/themeManager.xml")),
        ("theme/theme/themeManager.xml", Bytes("<a:themeManager xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>")),
        ("theme/theme/themeOverride1.xml", markup),
        ("theme/theme/_rels/themeManager.xml.rels", Leads(Office + "themeOverride", "themeOverride1.xml")));

    static byte[] Bytes(string markup) => Encoding.UTF8.GetBytes(Head + markup);

    static byte[] Types(params (string Part, string Type)[] parts) => Bytes(
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        + string.Concat(parts.Select(p => $"<Override PartName=\"{p.Part}\" ContentType=\"{p.Type}\"/>")) + "</Types>");

    static byte[] Leads(string type, string target) => Bytes($"<Relationships xmlns=\"{Relations}\"><Relationship Id=\"rId1\" Type=\"{type}\" Target=\"{target}\"/></Relationships>");

    static byte[] Pack(params (string Name, byte[] Data)[] parts)
    {
        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, data) in parts)
            {
                var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(data);
            }
        }
        return output.ToArray();
    }
}
