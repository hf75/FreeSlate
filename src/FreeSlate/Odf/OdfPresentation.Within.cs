using System.Xml.Linq;
using FreeSlate.Models;

namespace FreeSlate.Odf;

/// <summary>
/// The shapes of a text: they are drawn as a slide's, and the text takes them into its lines, gives them their place there and
/// writes their words itself.
/// </summary>
sealed partial class OdfPresentation
{
    /// <summary>Whether the shapes stand in a text, which writes their words.</summary>
    bool silent;

    /// <summary>The folder charts lie in.</summary>
    string folder = "/ppt";

    /// <summary>Whose words a shape shows: the element that holds the paragraphs, on the shape's p:txBody.</summary>
    public sealed record Speech(XElement Shape, XElement Holder)
    {
        /// <summary>What its paragraphs look like before they say anything themselves, where that is not said by the shape's style.</summary>
        public (OdfLook Paragraph, OdfLook Text)? Looks { get; init; }
    }

    public static OdfPresentation Within(OdfDocument document, OfficeParts parts) => new(document, parts) { silent = true, folder = "/word" };

    readonly Dictionary<(string Part, bool Master), Sheet> sheets = [];
    Sheet? first;

    Sheet On(string part, bool master)
    {
        if (sheets.TryGetValue((part, master), out var known))
            return known;
        var sheet = new Sheet { Part = part, Master = master, Page = document.Body, Look = OdfLook.Empty, Within = first };
        first ??= sheet;
        return sheets[(part, master)] = sheet;
    }

    /// <summary>A number no other shape of the document has.</summary>
    public uint Next(string part, bool master) => On(part, master).Next();

    /// <summary>The shapes an element of the text draws, as a slide has them.</summary>
    /// <param name="master">Whether its automatic styles are those of the master pages.</param>
    public IEnumerable<XElement> Shapes(XElement element, string part, bool master, XElement? click) => Shape(element, On(part, master), click);

    /// <summary>What names a shape (p:cNvPr).</summary>
    /// <param name="leads">What a click on an address does, for the areas of a picture.</param>
    public XElement Named(XElement shape, string part, bool master, string usual, XElement? click, Func<string, XElement?> leads) => Named(shape, On(part, master), usual, click, leads);

    /// <summary>How a shape looks: its style's graphic properties.</summary>
    public OdfLook Look(XElement shape, bool master) => LookOf(shape, master);

    /// <summary>What the paragraphs of a drawn shape look like before they say anything themselves.</summary>
    public (OdfLook Paragraph, OdfLook Text) Letters(XElement shape, bool master) => Below(shape, master, "")(0);

    public OdfPaint Paint(string part, bool master) => Paint(On(part, master));

    /// <summary>A scene as a model with the way it is seen, its part and the part of its picture; null where nothing of it can be seen.</summary>
    public (ModelView View, string Model, string Picture)? Model(XElement scene, OdfPlace place, string part, bool master) =>
        OdfScene.Body(scene, place.Width, place.Height, shape => LookOf(shape, master), Paint(part, master), scenes, master) is var (file, view, image) && parts.Picture(part, image) is { } picture
            ? (view, parts.Relate(part, ModelMarkup.Relationship, parts.Media(file, "model3d", "glb", ModelMarkup.ContentType)), picture) : null;

    /// <summary>A document within the file as Office embeds it: its program and the relationship of its part; null where it cannot be.</summary>
    public (string Program, string Id)? Embedded(XElement content, string part)
    {
        var held = content.Name.LocalName == "object" ? document.Object(content) : null;
        return Embedded(content, held) is var (program, name, type, bytes)
            ? (program, parts.Relate(part, type.Contains("oleObject", StringComparison.Ordinal) ? "oleObject" : "package", parts.Embedded(bytes, name, type))) : null;
    }

    /// <summary>A formula within the text, its letters as they look there.</summary>
    public static XElement? Bare(XElement formula, Func<string?, XElement> letters) => OdfMath.Read(formula, letters, letters: true);
}
