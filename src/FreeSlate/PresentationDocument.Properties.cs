using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

// What the file says about itself (catalog: package.properties): the properties PowerPoint's File > Info shows, as those of documents and workbooks.
public sealed partial class PresentationDocument
{
    const string CoreProperties = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", DublinCore = "http://purl.org/dc/elements/1.1/", DublinCoreTerms = "http://purl.org/dc/terms/",
        ExtendedProperties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", SchemaInstance = "http://www.w3.org/2001/XMLSchema-instance";

    XElement? PropertiesOf(string kind) => LinksOf("/").FirstOrDefault(r => !r.External && r.Is(kind) && (edit?.Exists(r.Target) ?? package.Exists(r.Target))) is { } link ? RootOf(link.Target) : null;

    /// <summary>The presentation's properties (docProps/core.xml and app.xml); a value null where it has none.</summary>
    public DocumentProperties Properties
    {
        get
        {
            var (core, app) = (PropertiesOf("core-properties"), PropertiesOf("extended-properties"));
            static string? Of(XElement? root, string name) => root?.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value is { Length: > 0 } value ? value : null;
            return new DocumentProperties
            {
                Title = Of(core, "title"), Subject = Of(core, "subject"), Author = Of(core, "creator"), Keywords = Of(core, "keywords"),
                Comments = Of(core, "description"), Category = Of(core, "category"), Status = Of(core, "contentStatus"),
                Company = Of(app, "Company"), Manager = Of(app, "Manager"),
                Created = DateTime.TryParse(Of(core, "created"), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var time) ? time : null,
            };
        }
    }

    /// <summary>
    /// Sets the properties given: one that is null stays as it is, an empty one is taken away. Nothing else is written, no name of a user and no date. Gives whether anything changed.
    /// </summary>
    public bool SetProperties(DocumentProperties given)
    {
        ArgumentNullException.ThrowIfNull(given);
        XNamespace core = CoreProperties, dc = DublinCore, terms = DublinCoreTerms, app = ExtendedProperties;
        var had = version;
        Edited(edit =>
        {
            // In the order PowerPoint writes them, with what stands between the ones set here.
            Say(edit, "core-properties", "/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                () => new XElement(core + "coreProperties", new XAttribute(XNamespace.Xmlns + "cp", CoreProperties), new XAttribute(XNamespace.Xmlns + "dc", DublinCore), new XAttribute(XNamespace.Xmlns + "dcterms", DublinCoreTerms),
                    new XAttribute(XNamespace.Xmlns + "xsi", SchemaInstance)),
                [
                    (dc + "title", given.Title), (dc + "subject", given.Subject), (dc + "creator", given.Author), (core + "keywords", given.Keywords), (dc + "description", given.Comments), (core + "lastModifiedBy", null),
                    (core + "revision", null), (terms + "created", given.Created is { } created ? (created.Kind == DateTimeKind.Local ? created.ToUniversalTime() : created).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture) : null),
                    (terms + "modified", null), (core + "category", given.Category), (core + "contentStatus", given.Status),
                ]);
            Say(edit, "extended-properties", "/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml", SlideList.OfficeRelationships + "/extended-properties", () => new XElement(app + "Properties"),
                [
                    (app + "TotalTime", null), (app + "Words", null), (app + "Application", null), (app + "PresentationFormat", null), (app + "Paragraphs", null), (app + "Slides", null), (app + "Notes", null), (app + "HiddenSlides", null),
                    (app + "MMClips", null), (app + "ScaleCrop", null), (app + "HeadingPairs", null), (app + "TitlesOfParts", null), (app + "Manager", given.Manager), (app + "Company", given.Company),
                ]);
        });
        return version != had;
    }

    static void Say(Edit edit, string kind, string file, string contentType, string type, Func<XElement> blank, (XName Name, string? Value)[] items)
    {
        if (Array.TrueForAll(items, i => string.IsNullOrEmpty(i.Value)) && (Array.TrueForAll(items, i => i.Value == null) || !edit.Relationships("/").Any(r => r.Is(kind))))
            return;
        var part = edit.Relationships("/").FirstOrDefault(r => !r.External && r.Is(kind) && edit.Exists(r.Target))?.Target;
        if (part == null)
        {
            part = edit.Add(file, contentType, blank());
            edit.Relate("/", type, part);
        }
        var root = edit.Root(part);
        for (var i = 0; i < items.Length; i++)
        {
            var (name, value) = items[i];
            var element = root.Elements().FirstOrDefault(e => e.Name.LocalName == name.LocalName);
            if (value == null || value == (element?.Value ?? ""))
                continue;
            if (value.Length == 0)
            {
                element!.Remove();
                continue;
            }
            if (element == null)
            {
                element = new XElement(name);
                if (name.LocalName == "created")
                    element.SetAttributeValue(XName.Get("type", SchemaInstance), "dcterms:W3CDTF");
                if (items[..i].Select(b => root.Elements().FirstOrDefault(e => e.Name.LocalName == b.Name.LocalName)).LastOrDefault(e => e != null) is { } before)
                    before.AddAfterSelf(element);
                else
                    root.AddFirst(element);
            }
            element.Value = value;
        }
    }
}
