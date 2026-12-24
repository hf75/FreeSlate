using System.Runtime.CompilerServices;
using System.Xml;
using FreeSlate.Vba;
using FreeSlate.Xlsx.CustomXml;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// What the nodes macros see belong to: a part of a workbook, or one of the three Excel shows of every workbook though its file keeps two of them elsewhere: the title and the author, the company and the
/// manager, and what a cover page says. These can be filled in, and nothing added or deleted there.
/// </summary>
sealed class XmlSource
{
    public const string CoverPage = "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}";

    const string Core = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", Words = "http://purl.org/dc/elements/1.1/",
        Extended = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", Cover = "http://schemas.microsoft.com/office/2006/coverPageProps";

    /// <summary>What workbooks say of themselves as XML, kept so that a node a macro holds stays the same.</summary>
    static readonly ConditionalWeakTable<Workbook, XmlSource[]> told = [];

    readonly CustomXmlTree? own;

    XmlSource(Workbook book, CustomXmlPart? part, int place, string id, string? xml)
    {
        (Book, Part, Place, Id) = (book, part, place, id);
        own = xml == null ? null : new CustomXmlTree(xml);
    }

    public Workbook Book { get; }

    /// <summary>The part of the workbook; null where the workbook has none of the kind yet.</summary>
    public CustomXmlPart? Part { get; private set; }

    /// <summary>1 to 3 for the parts every workbook has; 0 for those of programs.</summary>
    public int Place { get; }

    public string Id { get; }

    public bool IsBuiltIn => Place > 0;

    public static XmlSource Of(CustomXmlPart part, Workbook book) => new(book, part, 0, part.Id, null);

    /// <summary>All parts of a workbook in Excel's order: the three every workbook has, then those of programs.</summary>
    public static List<XmlSource> All(Workbook book)
    {
        var built = told.GetValue(book, static b =>
        [
            // The first of the namespaces is the one Excel calls ns0.
            new XmlSource(b, null, 1, "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}", $"<cp:coreProperties xmlns:dc=\"{Words}\" xmlns:cp=\"{Core}\"><dc:creator/><cp:keywords/><dc:description/><dc:subject/><dc:title/><cp:category/>"
                + "<cp:contentStatus/></cp:coreProperties>"),
            new XmlSource(b, null, 2, "{6668398D-A668-4E3E-A5EB-62B293D839F1}", $"<Properties xmlns=\"{Extended}\"><Company/><Manager/></Properties>"),
            new XmlSource(b, null, 3, CoverPage, $"<CoverPageProperties xmlns=\"{Cover}\"><PublishDate/><Abstract/><CompanyAddress/><CompanyPhone/><CompanyFax/><CompanyEmail/></CoverPageProperties>"),
        ]);
        var cover = book.CustomXml.Find(CoverPage);
        built[2].Part = cover;
        return [.. built, .. book.CustomXml.Where(p => p != cover).Select(p => Of(p, book))];
    }

    /// <summary>What the part says now.</summary>
    public CustomXmlTree Tree
    {
        get
        {
            if (Part != null)
                return Part.Tree;
            if (Place < 3)
            {
                foreach (var element in own!.Root!.ChildNodes.OfType<XmlElement>())
                {
                    var said = CustomXmlTree.Lines(Book.PropertyText(Place == 1, element.LocalName) ?? "");
                    if (CustomXmlTree.TextOf(element) == said)
                        continue;
                    element.InnerText = said;
                    element.IsEmpty = said.Length == 0;
                }
            }
            return own!;
        }
    }

    /// <summary>Notes that a node says something else, and has the workbook say it.</summary>
    public void Touch(XmlNode changed)
    {
        if (Part != null)
            Part.Touch();
        else if (Place == 3)
        {
            // The workbook gets the part now that it says something.
            var part = Book.CustomXml.AddEmpty(CoverPage);
            part.Replace(own!);
            Part = part;
        }
        else
        {
            for (var at = changed; at != null; at = at.ParentNode)
            {
                if (at is XmlElement element && element.ParentNode == own!.Root)
                    Book.SetPropertyText(Place == 1, element.LocalName, CustomXmlTree.TextOf(element));
            }
        }
        Errors.RemoveAll(e => e.IsCleared && Holds(e.Node, changed));
    }

    static bool Holds(XmlNode node, XmlNode changed)
    {
        for (var at = changed; at != null; at = at is XmlAttribute attribute ? attribute.OwnerElement : at.ParentNode)
        {
            if (at == node)
                return true;
        }
        return false;
    }

    /// <summary>What a program found wrong in the part.</summary>
    public List<XmlError> Errors => Tree.Errors;

    /// <summary>What Excel says of it, by its own number and in words of the engine's.</summary>
    public static VbaException Failed(int number, string text) => new(number, text);
}
