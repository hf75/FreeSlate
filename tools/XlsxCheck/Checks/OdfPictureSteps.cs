using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>Pictures of OpenDocument files with areas that lead somewhere, in texts, on slides, in drawings and on sheets.</summary>
public sealed partial class OdfPictureSteps : SmallSteps
{
    public override string Name => "odfpictures";

    string at = "";

    public override void Run(string folder)
    {
        at = folder;
        Areas();
        Outlined();
        Bitmaps();
    }

    const string Names = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" "
        + "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"";

    static byte[] File(string kind, string body, string styles) => Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Names} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.{kind}\">"
        + $"<office:styles/><office:automatic-styles><style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"20cm\" fo:page-height=\"15cm\" fo:margin-top=\"1cm\" fo:margin-bottom=\"1cm\" fo:margin-left=\"1cm\" fo:margin-right=\"1cm\"/></style:page-layout>{styles}"
        + $"</office:automatic-styles><office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/></office:master-styles><office:body>{body}</office:body></office:document>");

    /// <summary>What leads somewhere on the pages: where to and the box it has in CSS pixels, measured from its picture's corner.</summary>
    /// <param name="sheet">Whether the picture lies on a sheet: those print a little wider and higher than they are, so its size of 378 × 189 pixels counts.</param>
    static string Leading(List<PageScene> scenes, bool sheet = false)
    {
        static IEnumerable<SvgItem> Boxes(IEnumerable<SceneItem> items) => items.SelectMany(i => i is SvgItem box ? [box] : i is IHoldsItems holder ? Boxes(holder.Items) : []);
        var (wide, high) = sheet ? scenes.SelectMany(s => Boxes(s.Items)).Select(b => (378 / b.Width, 189 / b.Height)).First() : (1, 1);
        static IEnumerable<WrappedItem> All(IEnumerable<SceneItem> items) => items.SelectMany(i => i is WrappedItem wrapped && wrapped.Before.StartsWith("<a", StringComparison.Ordinal) ? [wrapped] : i is IHoldsItems holder ? All(holder.Items) : []);
        return string.Join(" | ", scenes.SelectMany(s => All(s.Items)).Reverse().Select(a =>
        {
            var numbers = Number().Matches(Arc().Replace(a.Items.OfType<ShapePathItem>().Single().Data, "$1 $2")).Select(m => double.Parse(m.Value, CultureInfo.InvariantCulture)).ToList();
            var (across, down) = (numbers.Where((_, i) => i % 2 == 0).ToList(), numbers.Where((_, i) => i % 2 == 1).ToList());
            return Link().Match(a.Before) is var link ? $"{(link.Groups[1].Success ? link.Groups[1].Value : link.Groups[2].Value)} {across.Min() * wide:0},{down.Min() * high:0} {across.Max() * wide:0},{down.Max() * high:0}" + (Title().Match(a.Before) is { Success: true } title ? " " + title.Value : "") : "";
        }));
    }

    [GeneratedRegex("href=\"(?:http://example.com/)?([^\"]*)\"|data-action=\"([^\"]*)\"")]
    private static partial Regex Link();

    /// <summary>A picture drawn as a page's own.</summary>
    [GeneratedRegex("data:image/svg[^;]*;base64,([^\"]*)\"")]
    private static partial Regex Inner();

    [GeneratedRegex("(?<= d=\")[^\"]*")]
    private static partial Regex Outline();

    [GeneratedRegex("<image width=\"([^\"]*)\" height=\"([^\"]*)\" transform=\"matrix\\(([^ ,]*)[ ,]+([^ ,]*)[ ,]+([^ ,]*)[ ,]+([^ ,]*)[ ,]+([^ ,]*)[ ,]+([^ ,)]*)\\)")]
    private static partial Regex Bitmap();

    [GeneratedRegex("(?<=<title>)[^<]*")]
    private static partial Regex Title();

    [GeneratedRegex(@"-?[0-9.]+")]
    private static partial Regex Number();

    /// <summary>Half an ellipse: what counts for its box is how far it reaches up and down at its middle.</summary>
    [GeneratedRegex(@"A([0-9.]+) ([0-9.]+) 0 1 1 [-0-9.]+ [-0-9.]+")]
    private static partial Regex Arc();

    static void Block(BinaryWriter to, int version, Action<BinaryWriter> content)
    {
        using var inner = new MemoryStream();
        using (var writer = new BinaryWriter(inner, Encoding.ASCII, leaveOpen: true))
            content(writer);
        to.Write((ushort)version);
        to.Write((uint)inner.Length);
        to.Write(inner.ToArray());
    }

    static void Numbers(BinaryWriter to, params int[] numbers)
    {
        foreach (var number in numbers)
            to.Write(number);
    }

    /// <summary>
    /// What a page shows of a picture 40 mm wide and high in LibreOffice's own metafile: commands of a number and what they say.
    /// </summary>
    string Played(string name, params (int Type, Action<BinaryWriter> Says)[] commands)
    {
        using var made = new MemoryStream();
        using (var file = new BinaryWriter(made, Encoding.ASCII, leaveOpen: true))
        {
            file.Write("VCLMTF"u8);
            Block(file, 1, head =>
            {
                head.Write(0u);
                Block(head, 1, map =>
                {
                    map.Write((ushort)0);
                    Numbers(map, 0, 0, 1, 1, 1, 1);
                    map.Write(true);
                });
                Numbers(head, 4000, 4000, commands.Length);
            });
            foreach (var (type, says) in commands)
            {
                file.Write((ushort)type);
                Block(file, 1, says);
            }
        }
        var path = Path.Combine(at, name + ".fodg");
        System.IO.File.WriteAllBytes(path, File("graphics", "<office:drawing><draw:page draw:name=\"One\" draw:master-page-name=\"Standard\"><draw:frame draw:style-name=\"fr\" svg:x=\"3cm\" svg:y=\"4cm\" svg:width=\"4cm\" svg:height=\"4cm\"><draw:image><office:binary-data>"
            + $"{Convert.ToBase64String(made.ToArray())}</office:binary-data></draw:image></draw:frame></draw:page></office:drawing>", "<style:style style:name=\"fr\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/></style:style>"));
        return Encoding.UTF8.GetString(Convert.FromBase64String(Inner().Match(PptxConverter.ToHtml(path)).Groups[1].Value));
    }

    /// <summary>
    /// A picture in LibreOffice's own metafile whose clipping region is an outline: of the gray square 40 mm wide only the triangle of the
    /// region shows, whether the outline stands just so behind the region's bands or in a block of its own.
    /// </summary>
    void Outlined()
    {
        static void Triangle(BinaryWriter to, bool flags)
        {
            to.Write((ushort)1);
            to.Write((ushort)3);
            Numbers(to, 0, 0, 4000, 0, 0, 4000);
            if (flags)
                to.Write(false);
        }
        foreach (var (what, block) in new[] { ("just so", false), ("in a block of its own", true) })
        {
            var drawn = Played("outlined", (132, line => { line.Write(0u); line.Write(false); }), (133, fill => { fill.Write(0x808080u); fill.Write(true); }), (128, clip =>
            {
                Block(clip, 2, region =>
                {
                    region.Write((ushort)1);
                    region.Write((ushort)3);
                    region.Write((ushort)0);
                    Numbers(region, 0, 3999);
                    region.Write((ushort)1);
                    Numbers(region, 0, 3999);
                    region.Write((ushort)2);
                    region.Write(true);
                    if (block)
                        Block(region, 1, to => Triangle(to, flags: true));
                    else
                        Triangle(region, flags: false);
                });
                clip.Write(true);
            }), (103, square => Numbers(square, 0, 0, 3999, 3999)));
            Is($"An outlined region of a metafile, {what}", "M0 0L151 0L0 151Z around M0 0L150.962 0L150.962 150.962L0 150.962Z", string.Join(" around ", Outline().Matches(drawn).Select(m => m.Value)));
        }
    }

    /// <summary>Bitmaps within a metafile of LibreOffice, with a mask and without: 5 mm wide, 10 mm from its left and 20 mm from its upper edge.</summary>
    void Bitmaps()
    {
        static void Squares(BinaryWriter to, params byte[] grays)
        {
            to.Write("BM"u8);
            Numbers(to, 70, 0, 54, 40, 2, 2, 24 << 16 | 1, 0, 16, 0, 0, 0, 0);
            for (var y = 1; y >= 0; y--)
            {
                foreach (var gray in new[] { grays[y * 2], grays[y * 2 + 1] })
                    to.Write([gray, gray, gray]);
                to.Write((ushort)0);
            }
        }
        foreach (var masked in new[] { false, true })
        {
            var drawn = Played("bitmap", (masked ? 120 : 117, to =>
            {
                Squares(to, 10, 80, 150, 220);
                if (masked)
                {
                    Numbers(to, 0x25091962, unchecked((int)0xACB20201));
                    to.Write((byte)2);
                    Squares(to, 0, 255, 0, 0);
                }
                Numbers(to, 1000, 2000, 500, 500);
            }));
            var said = Bitmap().Match(drawn).Groups.Values.Skip(1).Select(g => double.Parse(g.Value, CultureInfo.InvariantCulture)).ToArray();
            Is("A bitmap of a metafile" + (masked ? " with a mask" : ""), "19 19 at 38 76", $"{said[0] * said[2]:0} {said[1] * said[5]:0} at {said[6]:0} {said[7]:0}");
        }
    }

    /// <summary>Areas of a picture that lead somewhere.</summary>
    void Areas()
    {
        const string map = "<draw:image-map><draw:area-rectangle xlink:type=\"simple\" xlink:href=\"http://example.com/rect\" office:target-frame-name=\"_blank\" xlink:show=\"new\" office:name=\"R1\" svg:x=\"0.5cm\" svg:y=\"0.25cm\" svg:width=\"1cm\" svg:height=\"0.5cm\">"
            + "<svg:title>Rect</svg:title><svg:desc>A rectangle</svg:desc></draw:area-rectangle><draw:area-polygon xlink:type=\"simple\" xlink:href=\"http://example.com/poly\" office:name=\"P1\" svg:x=\"3.6cm\" svg:y=\"0.2cm\" svg:width=\"1cm\" svg:height=\"1.2cm\" svg:viewBox=\"0 0 1000 1200\" draw:points=\"0,0 1000,600 0,1200\"/>"
            + "<draw:area-rectangle xlink:type=\"simple\" xlink:href=\"#There\" office:name=\"R2\" svg:x=\"0.5cm\" svg:y=\"1.5cm\" svg:width=\"1cm\" svg:height=\"0.5cm\"/><draw:area-rectangle xlink:type=\"simple\" xlink:href=\"http://example.com/off\" draw:nohref=\"nohref\" office:name=\"R3\" svg:x=\"2cm\" svg:y=\"1.8cm\" svg:width=\"1cm\" svg:height=\"0.5cm\"/></draw:image-map>";
        var pixels = new byte[200 * 100 * 4];
        Array.Fill(pixels, (byte)200);
        var picture = Convert.ToBase64String(FreeSlate.Metafiles.Png.Encode(200, 100, pixels));
        string Frame(string place) => $"<draw:frame draw:style-name=\"fr\" draw:name=\"Pic\" {place} svg:x=\"3cm\" svg:y=\"4cm\" svg:width=\"10cm\" svg:height=\"5cm\"><draw:image><office:binary-data>{picture}</office:binary-data></draw:image>{map}<svg:title>Picture</svg:title></draw:frame>";
        const string free = "<style:style style:name=\"fr\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\" style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\"/></style:style>";
        // As LibreOffice puts them on a web page: by the picture's own size of 200 × 100 pixels at 96 to the inch, shown 378 pixels wide.
        const string near = "rect 36,18 107,54 Rect | poly 257,14 329,100 | ", far = " 36,107 107,143";
        // The areas a file has, what it says of them in its own units.
        static string Told(byte[] flat) => string.Join(" | ", XDocument.Parse(Encoding.UTF8.GetString(flat)).Descendants().Where(e => e.Name.LocalName.StartsWith("area-", StringComparison.Ordinal)).Select(e => e.Name.LocalName[5..] + " "
            + string.Join(' ', e.Attributes().Where(a => a.Name.LocalName is "href" or "nohref" or "name" or "target-frame-name").OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => a.Value)) + " "
            + string.Join(' ', new[] { "x", "y", "width", "height" }.Select(n => e.Attributes().First(a => a.Name.LocalName == n).Value).Select(v => v.EndsWith("cm", StringComparison.Ordinal) ? double.Parse(v[..^2], CultureInfo.InvariantCulture) : double.Parse(v[..^2], CultureInfo.InvariantCulture) / 72 * 2.54)
                .Select(v => v.ToString("0.00", CultureInfo.InvariantCulture))) + (e.Attributes().FirstOrDefault(a => a.Name.LocalName == "points") is { } points && e.Attributes().First(a => a.Name.LocalName == "viewBox").Value.Split(' ') is var view
                ? " " + string.Join(' ', points.Value.Split(' ').Select(p => p.Split(',')).Select(p => $"{Share(p[0], view[2])};{Share(p[1], view[3])}")) : "")
            + string.Concat(e.Elements().Select(c => " " + c.Value))));
        static string Share(string part, string whole) => (double.Parse(part, CultureInfo.InvariantCulture) / double.Parse(whole, CultureInfo.InvariantCulture)).ToString("0.0", CultureInfo.InvariantCulture);
        string Files(string there) => "rectangle http://example.com/rect R1 _blank 0.50 0.25 1.00 0.50 Rect A rectangle | polygon http://example.com/poly P1 3.60 0.20 1.00 1.20 0.0;0.0 1.0;0.5 0.0;1.0 | rectangle "
            + there + " R2 0.50 1.50 1.00 0.50 | rectangle http://example.com/off R3 nohref 2.00 1.80 1.00 0.50";

        using (var text = WordDocument.Open(File("text", "<office:text><text:p>" + Frame("text:anchor-type=\"paragraph\"") + "</text:p><text:p><text:bookmark text:name=\"There\"/>There</text:p></office:text>", free)))
        {
            string Drawn(WordDocument document, string ending)
            {
                var path = Path.Combine(at, "areas" + ending);
                document.Save(path);
                return Leading(DocxConverter.ToScenes(path));
            }
            Is("Areas of a picture in a text", near + "#There" + far, Drawn(text, ".fodt"));
            using var word = WordDocument.Open(text.ToArray(WordFormat.OpenXml));
            Is("Areas of a picture in a text, as a Word document", near + "#There" + far, Drawn(word, ".docx"));
            using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
            Is("Areas of a picture in a text, written anew", near + "#There" + far, Drawn(anew, ".fodt"));
            Is("Areas of a picture in a text, in the file written anew", Files("#There"), Told(System.IO.File.ReadAllBytes(Path.Combine(at, "areas.fodt"))));
        }
        foreach (var (kind, holder, ending) in new[] { ("presentation", "presentation", ".fodp"), ("graphics", "drawing", ".fodg") })
        {
            static string Page(string name, string content) => $"<draw:page draw:name=\"{name}\" draw:master-page-name=\"Standard\">{content}</draw:page>";
            using var deck = PresentationDocument.Open(File(kind, $"<office:{holder}>" + Page("One", Frame("")) + Page("There", "") + $"</office:{holder}>", free));
            string Drawn(PresentationDocument document, string to)
            {
                var path = Path.Combine(at, "areas" + to);
                document.Save(path);
                return Leading(PptxConverter.ToScenes(path));
            }
            Is("Areas of a picture on a slide, " + ending, near + "#slide-2" + far, Drawn(deck, ending));
            using var office = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenXml));
            Is("Areas of a picture on a slide, as a presentation of PowerPoint, " + ending, near + "#slide-2" + far, Drawn(office, ".pptx"));
            using var anew = PresentationDocument.Open(office.ToArray(PresentationFormat.OpenDocument));
            Is("Areas of a picture on a slide, written anew, " + ending, near + "#slide-2" + far, Drawn(anew, ".fodp"));
            Is("Areas of a picture on a slide, in the file written anew, " + ending, Files("#There"), Told(System.IO.File.ReadAllBytes(Path.Combine(at, "areas.fodp"))));
        }
        const string row = "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>One</text:p></table:table-cell></table:table-row>";
        foreach (var fastened in new[] { false, true })
        {
            var (how, there) = (fastened ? "in a cell" : "on the page", Frame("").Replace("#There", "#Other.B3", StringComparison.Ordinal));
            var table = fastened ? row.Replace("</table:table-cell>", there + "</table:table-cell>", StringComparison.Ordinal) : $"<table:shapes>{there}</table:shapes>{row}";
            using var book = Workbook.Open(File("spreadsheet", $"<office:spreadsheet><table:table table:name=\"Data\">{table}</table:table><table:table table:name=\"Other\">{row}</table:table></office:spreadsheet>", free));
            string Drawn(Workbook workbook, string to)
            {
                var path = Path.Combine(at, "areas" + to);
                workbook.Save(path);
                return Leading(XlsxConverter.ToScenes(path, sheet: "Data"), sheet: true);
            }
            // What leads to another place of the workbook is not drawn as a link: the pages have no such places.
            Is($"Areas of a picture {how} of a sheet", near[..^3], Drawn(book, ".fods"));
            using var office = Workbook.Open(book.ToArray());
            Is($"Areas of a picture {how} of a sheet, as a workbook of Excel", near[..^3], Drawn(office, ".xlsx"));
            using var anew = Workbook.Open(office.ToArray(WorkbookFormat.OpenDocument));
            Is($"Areas of a picture {how} of a sheet, written anew", near[..^3], Drawn(anew, ".fods"));
            Is($"Areas of a picture {how} of a sheet, in the file written anew", Files("#Other.B3"), Told(System.IO.File.ReadAllBytes(Path.Combine(at, "areas.fods"))));
        }
    }
}
