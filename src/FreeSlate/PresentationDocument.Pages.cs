using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;
using ShapeLook = FreeSlate.Xlsx.ShapeLook;

namespace FreeSlate;

// What a slide is as a whole: whether the show leaves it out, its layout, its background (catalog: presentation.layouts, presentation.hiddenSlides, background).
public sealed partial class PresentationDocument
{
    /// <summary>Has the slide show leave a slide out, or show it again.</summary>
    public void HideSlide(uint slide, bool hide = true) => Edited(edit =>
    {
        var root = edit.Root(SlideOf(slide).Part);
        if (hide != ((string?)root.Attribute("show") is "0" or "false"))
            root.SetAttributeValue("show", hide ? "0" : null);
    });

    /// <summary>The layout a slide is made after (see <see cref="Layouts"/>); an empty part where it has none.</summary>
    public (string Part, string Name) LayoutOf(uint slide) =>
        At(slide) is { LayoutPart: { } part, Layout: { } layout } ? (part, layout.Root?.Element(Ns.P + "cSld").Str("name") ?? "") : ("", "");

    // ---- Layouts

    /// <summary>What a placeholder of a slide holds, by the type of the placeholders made for it.</summary>
    static string Held(XElement shape) => KindOf(shape) switch
    {
        SlideShapeKind.Shape => "text",
        SlideShapeKind.Picture => "pic",
        SlideShapeKind.Table => "tbl",
        SlideShapeKind.Chart => "chart",
        SlideShapeKind.SmartArt => "dgm",
        SlideShapeKind.Video or SlideShapeKind.Audio => "media",
        _ => "object",
    };

    static bool IsTitle(string type) => type is "title" or "ctrTitle";

    static bool IsFooter(string type) => type is "dt" or "ftr" or "sldNum" or "hdr";

    static bool IsEmpty(XElement shape) => shape.Name.LocalName == "sp" && shape.Element(Ns.P + "txBody")?.Elements(Ns.A + "p").All(p => SlideText.Of(p).Length == 0) != false;

    /// <summary>
    /// Whether what a placeholder holds goes into a place of a layout, the better the smaller the number; null for not at all. Measured: a text finds a place for texts of whatever type, one of its own type
    /// first; a picture or a table one of its own, one for anything, at last one for pictures.
    /// </summary>
    static int? Suits(string place, string type, string held)
    {
        if (IsTitle(place) || IsTitle(type))
            return IsTitle(place) && IsTitle(type) ? place == type ? 0 : 1 : null;
        if (IsFooter(place) || IsFooter(type))
            return place == type ? 0 : null;
        if (held == "text")
            return place == type ? 0 : place is "body" or "subTitle" or "obj" && type is "body" or "subTitle" or "obj" ? 1 : null;
        return place == held || place == type && place != "pic" && place != "body" ? 0 : place == "obj" ? 1 : place is "pic" or "clipArt" ? 2 : null;
    }

    /// <summary>What goes into each place of a layout, by its index; null for nothing. What holds something comes before what is empty, a place of its own type before any other.</summary>
    static int?[] Taken(IReadOnlyList<string> places, IReadOnlyList<(string Type, string Holds, bool Empty)> held)
    {
        var takes = new int?[places.Count];
        var gone = new bool[held.Count];
        foreach (var empty in new[] { false, true })
        {
            for (var grade = 0; grade < 3; grade++)
            {
                for (var p = 0; p < places.Count; p++)
                {
                    for (var i = 0; takes[p] == null && i < held.Count; i++)
                    {
                        if (!gone[i] && held[i].Empty == empty && Suits(places[p], held[i].Type, held[i].Holds) == grade)
                            (takes[p], gone[i]) = (i, true);
                    }
                }
            }
        }
        return takes;
    }

    /// <summary>Has a slide stand on another layout.</summary>
    void Lay(Edit edit, uint slide, string part)
    {
        if (edit.Relationships(PartOf(slide)).FirstOrDefault(r => r.Is("slideLayout")) is { } related)
            edit.Retarget(PartOf(slide), related.Id, part);
        else
            edit.Relate(PartOf(slide), "slideLayout", part);
    }

    static List<(XElement Shape, XElement Ph)> PlacesOf(XElement? root) =>
        [.. MarkupCompatibility.Shown(TreeOf(root ?? new XElement("none")) ?? new XElement("none")).Where(IsShape).Select(e => (Shape: e, Ph: Placeholders.Ph(e))).Where(p => p.Ph != null).Select(p => (p.Shape, p.Ph!))];

    /// <summary>Where a layout has a placeholder, by itself or by its master.</summary>
    static ObjectFrame? PlaceIn(XElement place, XDocument? master)
    {
        XElement? Of(XElement? shape) => shape?.Element(Ns.P + "spPr")?.Element(Ns.A + "xfrm");
        return (Of(place) ?? Of(Placeholders.InMaster(master, Placeholders.Ph(place)!))) is { } transform ? Read(transform) : null;
    }

    static readonly string[] PlaceAttributes = ["type", "orient", "sz", "idx"];

    static string NameOf(XElement shape) => (string?)shape.Elements().FirstOrDefault()?.Element(Ns.P + "cNvPr")?.Attribute("name") ?? "";

    /// <summary>The empty placeholder of a slide for one of its layout, named as PowerPoint names them: the number of the layout's name becomes the new one's.</summary>
    static XElement EmptyPlace(XElement place, uint id)
    {
        var name = NameOf(place).TrimEnd("0123456789".ToCharArray()).TrimEnd();
        return SlideList.Placeholder(id, $"{(name.Length > 0 ? name : "Placeholder")} {(id - 1).ToString(CultureInfo.InvariantCulture)}", Placeholders.Ph(place)!);
    }

    /// <summary>
    /// Gives a slide another layout, or its own once more. As in PowerPoint what its placeholders hold goes into the places of the new layout, in the order these have, a text into one for texts, a picture into
    /// one for pictures, and takes their place and size; places nothing goes into come empty, empty ones there is no place for go, and what finds no place stays on the slide as it is, at the edge that is nearer.
    /// </summary>
    /// <param name="layout">The layout's part or its name, one of <see cref="Layouts"/>.</param>
    /// <exception cref="ArgumentException">The presentation has no such layout.</exception>
    public void SetLayout(uint slide, string layout)
    {
        var part = LayoutPart(layout);
        Edited(edit =>
        {
            var root = edit.Root(SlideOf(slide).Part);
            var tree = TreeOf(root) ?? throw new NotSupportedException("The slide has no shape tree.");
            var document = context.Load(part);
            var master = package.FirstRelationship(part, "slideMaster") is { External: false } link && package.Exists(link.Target) ? context.Load(link.Target) : null;
            var held = PlacesOf(root).Select(p => (p.Shape, p.Ph, Type: Placeholders.Type(p.Ph), Holds: Held(p.Shape), Empty: IsEmpty(p.Shape), Frame: FrameOf(slide, p.Shape), Own: HasPlace(p.Shape))).ToList();
            var places = PlacesOf(document.Root).ToList();
            var takes = Taken([.. places.Select(p => Placeholders.Type(p.Ph))], [.. held.Select(h => (h.Type, h.Holds, h.Empty))]);
            Lay(edit, slide, part);

            // The placeholders lie one after another where the lowest of them lay, in the order of the layout, those without a place after them (measured).
            var anchor = held.Count > 0 ? Unit(held[0].Shape).ElementsBeforeSelf().LastOrDefault() : null;
            var next = NextId(root);
            var row = new List<XElement>();
            for (var p = 0; p < places.Count; p++)
            {
                var (place, ph) = places[p];
                if (takes[p] is { } at)
                {
                    var (shape, _, _, _, empty, frame, _) = held[at];
                    var unit = Unit(shape);
                    if (empty)
                    {
                        // An empty one is made anew, but stays the object it was.
                        var made = EmptyPlace(place, ShapeId(shape));
                        unit.ReplaceWith(made);
                        unit = made;
                    }
                    else
                    {
                        foreach (var twin in Twins(shape))
                            Placeholders.Ph(twin)?.ReplaceAttributes(ph.Attributes().Where(a => PlaceAttributes.Contains(a.Name.LocalName)));
                        if (PlaceIn(place, master) is { } box)
                            Placed(edit, slide, shape, frame, box, Placeholders.Type(ph) == "pic");
                    }
                    row.Add(unit);
                }
                else if (!IsFooter(Placeholders.Type(ph)))
                    row.Add(EmptyPlace(place, next++));
            }
            for (var i = 0; i < held.Count; i++)
            {
                if (takes.Contains(i))
                    continue;
                var (shape, _, _, _, empty, frame, own) = held[i];
                if (empty)
                {
                    Take(edit, slide, shape);
                    continue;
                }
                // What finds no place keeps where it was, but for how far across: it stands at the slide's nearer edge (measured).
                if (!own)
                    frame = frame with { X = frame.X <= context.SlideWidth - frame.X - frame.Width ? 0 : context.SlideWidth - frame.Width };
                foreach (var twin in Twins(shape))
                {
                    Placeholders.Ph(twin)?.SetAttributeValue("idx", "4294967295");
                    Write(twin, frame);
                }
                row.Add(Unit(shape));
            }
            foreach (var unit in row.Where(u => u.Parent != null))
                unit.Remove();
            if (anchor != null)
                anchor.AddAfterSelf(row);
            else
                row.ForEach(u => Lay(root, u));
            foreach (var shape in PlacesOf(root).Select(p => p.Shape).Where(e => e.Name.LocalName == "sp"))
                Fit(edit, slide, shape);
        });
    }

    /// <summary>Whether a shape says itself where it stands.</summary>
    static bool HasPlace(XElement shape) => (shape.Element(Ns.P + "spPr") ?? shape.Element(Ns.P + "grpSpPr"))?.Element(Ns.A + "xfrm") != null || shape.Element(Ns.P + "xfrm")?.Element(Ns.A + "ext").Long("cx") > 0;

    /// <summary>
    /// Puts what a placeholder holds into a place of the slide's layout: a text takes it as the layout has it, a picture fills a place for pictures and stands in the middle of any other as large as it is or as
    /// fits, a table gets the width with its margins, all else the whole place.
    /// </summary>
    void Placed(Edit edit, uint slide, XElement shape, ObjectFrame had, ObjectFrame box, bool forPictures)
    {
        var it = new SlideShape(this, slide, ShapeId(shape));
        switch (KindOf(shape))
        {
            case SlideShapeKind.Shape or SlideShapeKind.Connector:
                foreach (var twin in Twins(shape))
                    twin.Element(Ns.P + "spPr")?.Elements(Ns.A + "xfrm").Remove();
                break;
            case SlideShapeKind.Picture or SlideShapeKind.Video or SlideShapeKind.Audio:
                var size = KindOf(shape) == SlideShapeKind.Picture ? it.OriginalSize ?? (had.Width / Units.EmuPerPoint, had.Height / Units.EmuPerPoint) : (Width: had.Width / Units.EmuPerPoint, Height: had.Height / Units.EmuPerPoint);
                if (forPictures && KindOf(shape) == SlideShapeKind.Picture)
                {
                    foreach (var twin in Twins(shape))
                    {
                        twin.Element(Ns.P + "spPr")?.Elements(Ns.A + "xfrm").Remove();
                        SlideShape.Cut(twin, WordDocument.Filling(box.Width, box.Height, size.Width, size.Height));
                    }
                    break;
                }
                if (KindOf(shape) == SlideShapeKind.Picture)
                    Twins(shape).ForEach(t => SlideShape.Cut(t, PictureCrop.None));
                PutFrame(slide, shape, SlideShape.Within(box, size));
                break;
            case SlideShapeKind.Table:
                var share = had.Width > 0 ? box.Width / had.Width : 1;
                it.Put(new ObjectFrame(box.X, box.Y, box.Width, had.Height), true);
                // The margins at the sides grow or shrink with the columns (measured: 7.2 points in a table made 486 wide of 828 are 4.23).
                foreach (var cell in it.TableElement!.Descendants(Ns.A + "tcPr"))
                {
                    cell.SetAttributeValue("marL", Whole((cell.Long("marL") ?? 91440) * share));
                    cell.SetAttributeValue("marR", Whole((cell.Long("marR") ?? 91440) * share));
                }
                it.Table!.Settle();
                break;
            default:
                it.Put(box, true);
                break;
        }
    }

    static string Whole(double value) => ((long)Math.Round(value, MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture);

    /// <summary>
    /// Gives the placeholders of a slide the place, the size and the look of letters and paragraphs their layout gives them, as PowerPoint's Reset does, and brings back those that are missing. What a placeholder
    /// was given for a fill, a line and margins stays (measured), as do links in its text and all other objects.
    /// </summary>
    public void ResetSlide(uint slide) => Edited(edit =>
    {
        var at = At(slide);
        if (at.Layout == null)
            return;
        var root = edit.Root(PartOf(slide));
        var places = PlacesOf(at.Layout.Root);
        var taken = new HashSet<XElement>();
        foreach (var (shape, ph) in PlacesOf(root))
        {
            var place = Placeholders.InLayout(at.Layout, ph);
            if (place != null)
                taken.Add(place);
            if (place != null && PlaceIn(place, at.Master) is { } box)
                Placed(edit, slide, shape, FrameOf(slide, shape), box, Placeholders.Type(Placeholders.Ph(place)!) == "pic");
            if (shape.Element(Ns.P + "txBody") is not { } body)
                continue;
            foreach (var paragraph in body.Elements(Ns.A + "p"))
            {
                if (paragraph.Element(Ns.A + "pPr") is { } form)
                {
                    form.Attributes().Where(a => a.Name.LocalName != "lvl").Remove();
                    form.Elements().Remove();
                    if (!form.HasAttributes)
                        form.Remove();
                }
                foreach (var letters in paragraph.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr").ToList())
                {
                    letters.Attributes().Where(a => a.Name.LocalName is not ("lang" or "altLang" or "dirty" or "err" or "smtClean" or "noProof")).Remove();
                    letters.Elements().Where(e => e.Name.LocalName is not ("hlinkClick" or "hlinkMouseOver")).Remove();
                }
            }
            Fit(edit, slide, shape);
        }
        XElement? before = null;
        foreach (var (place, ph) in places)
        {
            if (taken.Contains(place) || IsFooter(Placeholders.Type(ph)))
            {
                before = PlacesOf(root).Where(p => Placeholders.InLayout(at.Layout, p.Ph) == place).Select(p => Unit(p.Shape)).LastOrDefault() ?? before;
                continue;
            }
            var made = EmptyPlace(place, NextId(root));
            if (before != null)
                before.AddAfterSelf(made);
            else if (PlacesOf(root) is [var (first, _), ..])
                Unit(first).AddBeforeSelf(made);
            else
                Lay(root, made);
            before = made;
        }
    });

    // ---- Backgrounds

    /// <summary>
    /// The fill of a slide's own background: deck.Background(slide).Fill = StyleColor.FromRgb(0x203040), a gradient, a pattern or a picture as any shape has them. Where the slide has none, as at the beginning,
    /// it says nothing, and the slide shows its layout's or master's; it does again once the fill is taken away (Fill = null). A background has neither a line nor effects.
    /// </summary>
    public ShapeLook Background(uint slide)
    {
        XElement Data() => RootOf(PartOf(slide)).Element(Ns.P + "cSld") ?? throw new NotSupportedException("The slide holds nothing.");
        void Change(Action change) => Edited(_ =>
        {
            var data = Data();
            if (data.Element(Ns.P + "bg") == null)
                data.AddFirst(new XElement(Ns.P + "bg"));
            var background = data.Element(Ns.P + "bg")!;
            change();
            var look = background.Element(Ns.P + "bgPr");
            look?.Elements().Where(e => e.Name.LocalName is not ("noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" or "effectLst" or "effectDag" or "extLst")).Remove();
            if (look?.Elements().FirstOrDefault() is not { } fill || !fill.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal))
            {
                background.Remove();
                return;
            }
            background.Elements(Ns.P + "bgRef").Remove();
            look.Elements().Where(e => e.Name.LocalName is "effectLst" or "effectDag").Remove();
            fill.AddAfterSelf(new XElement(Ns.A + "effectLst"));
        });
        return new ShapeLook(() => Data().Element(Ns.P + "bg") ?? new XElement(Ns.P + "bg"), "bgPr", Change, 9525, ["bgPr", "bgRef"]) { Home = () => (new SlideHome(this, slide), PartOf(slide)) };
    }

    /// <summary>Whether a slide has a background of its own.</summary>
    public bool HasBackground(uint slide) => RootOf(PartOf(slide)).Element(Ns.P + "cSld")?.Element(Ns.P + "bg") != null;

    /// <summary>Whether a slide shows the objects of its layout and master that are no placeholders, such as a logo (Hide Background Graphics turns it off).</summary>
    public bool ShowsMasterObjects(uint slide) => (string?)RootOf(PartOf(slide)).Attribute("showMasterSp") is not ("0" or "false");

    /// <summary>Has a slide show the objects of its layout and master, or not.</summary>
    public void ShowMasterObjects(uint slide, bool show = true) => Edited(edit =>
    {
        if (show != ShowsMasterObjects(slide))
            edit.Root(PartOf(slide)).SetAttributeValue("showMasterSp", show ? null : "0");
    });
}
