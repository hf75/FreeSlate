using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Fonts;
using FreeSlate.Pptx;

namespace FreeSlate;

public sealed partial class PresentationDocument
{
    /// <summary>
    /// A new presentation: one empty slide for the title, and a master with nine layouts in a design of FreeSlate's own, which takes slides of any size (title slide, title and content, section, two contents, comparison,
    /// title only, blank, content and text, picture and text; see <see cref="Layouts"/>).
    /// </summary>
    /// <param name="width">The slides' width in points, 72 to 4032: 960 for slides of 16 to 9, 720 for those of 4 to 3.</param>
    /// <param name="height">The slides' height in points, 72 to 4032.</param>
    /// <param name="font">The font of its texts.</param>
    /// <param name="headings">The font of its titles; null for the same.</param>
    /// <param name="culture">The language its texts are written in; null for that of the program.</param>
    public static PresentationDocument New(double width = 960, double height = 540, string font = "Calibri", string? headings = null, FontLocator? fonts = null, CultureInfo? culture = null)
    {
        if (!(width is >= 72 and <= 4032 && height is >= 72 and <= 4032))
            throw new ArgumentOutOfRangeException(nameof(width), "A slide is 72 to 4032 points (1 to 56 inches) wide and high.");
        ArgumentException.ThrowIfNullOrWhiteSpace(font);
        if (headings != null)
            ArgumentException.ThrowIfNullOrWhiteSpace(headings);
        culture ??= CultureInfo.CurrentCulture;
        var language = culture.Name.Length > 0 ? culture.Name : "en-US";
        using var empty = Open(Blank(new DeckDesign(width, height, language), font, headings ?? font), fonts: fonts, culture: culture);
        empty.AddSlide(0, empty.Layouts[0].Part);
        // Opened anew it has nothing to undo.
        return Open(empty.ToArray(), fonts: fonts, culture: culture);
    }

    /// <summary>The package of a presentation without slides: only what PowerPoint and this engine need of it.</summary>
    static byte[] Blank(DeckDesign design, string font, string headings)
    {
        const string kind = "application/vnd.openxmlformats-officedocument.";
        const string relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        XNamespace packages = "http://schemas.openxmlformats.org/package/2006/relationships", types = "http://schemas.openxmlformats.org/package/2006/content-types";
        var parts = new List<(string Name, string Type, XElement Root, (string Type, string Target)[] Links)>
        {
            ("ppt/presentation.xml", kind + "presentationml.presentation.main+xml", design.Presentation("rId1"), [("slideMaster", "slideMasters/slideMaster1.xml"), ("presProps", "presProps.xml"), ("theme", "theme/theme1.xml"), ("tableStyles", "tableStyles.xml")]),
            ("ppt/presProps.xml", kind + "presentationml.presProps+xml", new XElement(Ns.P + "presentationPr", new XAttribute(XNamespace.Xmlns + "p", Ns.P.NamespaceName)), []),
            ("ppt/tableStyles.xml", kind + "presentationml.tableStyles+xml", new XElement(Ns.A + "tblStyleLst", new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName), new XAttribute("def", BuiltInTableStyles.Usual)), []),
            ("ppt/theme/theme1.xml", kind + "theme+xml", DeckDesign.Theme(headings, font), []),
            ("ppt/slideMasters/slideMaster1.xml", kind + "presentationml.slideMaster+xml", design.Master(Enumerable.Range(1, DeckDesign.Count).Select(i => "rId" + Number(i))),
                [.. Enumerable.Range(1, DeckDesign.Count).Select(i => ("slideLayout", $"../slideLayouts/slideLayout{Number(i)}.xml")), ("theme", "../theme/theme1.xml")]),
        };
        parts.AddRange(design.Layouts().Select((layout, i) => ($"ppt/slideLayouts/slideLayout{Number(i + 1)}.xml", kind + "presentationml.slideLayout+xml", layout, new[] { ("slideMaster", "../slideMasters/slideMaster1.xml") })));

        using var package = new MemoryStream();
        using (var zip = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(zip, "[Content_Types].xml", new XElement(types + "Types", new XElement(types + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(types + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")), parts.Select(p => new XElement(types + "Override", new XAttribute("PartName", "/" + p.Name), new XAttribute("ContentType", p.Type)))));
            Write(zip, "_rels/.rels", Links([("officeDocument", "ppt/presentation.xml")]));
            foreach (var (name, _, root, links) in parts)
            {
                Write(zip, name, root);
                if (links.Length > 0)
                    Write(zip, name.Insert(name.LastIndexOf('/') + 1, "_rels/") + ".rels", Links(links));
            }
        }
        return package.ToArray();

        static string Number(int i) => i.ToString(CultureInfo.InvariantCulture);

        XElement Links(IEnumerable<(string Type, string Target)> links) => new(packages + "Relationships",
            links.Select((l, i) => new XElement(packages + "Relationship", new XAttribute("Id", "rId" + Number(i + 1)), new XAttribute("Type", relation + l.Type), new XAttribute("Target", l.Target))));

        static void Write(ZipArchive zip, string name, XElement root)
        {
            using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
            stream.Write(Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + root.ToString(SaveOptions.DisableFormatting)));
        }
    }
}
