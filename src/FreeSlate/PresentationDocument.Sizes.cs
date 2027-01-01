using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>What becomes of the objects of slides that get smaller, as PowerPoint asks.</summary>
public enum SlideFit
{
    /// <summary>Everything is made smaller until it fits on the new slide.</summary>
    EnsureFit,

    /// <summary>Everything stays as large as it can; what then lies beyond the slide's edge is not shown.</summary>
    Maximize,
}

// The size of the slides (catalog: presentation.slideSize) and what PowerPoint does to their contents with it, measured with its object model (PowerPoint 365).
public sealed partial class PresentationDocument
{
    /// <summary>The size of the slides in points: 960 by 540 for new presentations, 720 by 540 for those of proportions 4 to 3.</summary>
    public (double Width, double Height) SlideSize => (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);

    /// <summary>
    /// Gives the slides another size. As in PowerPoint the masters and layouts are stretched with the slide, each side by itself; the objects of the slides keep their proportions and their distance from the
    /// middle: they stay as large as they are on a slide that grows, and get smaller with their letters, margins and indents on one that shrinks. Lines keep their width.
    /// </summary>
    /// <param name="width">The width in points, 72 to 4032.</param>
    /// <param name="height">The height in points, 72 to 4032.</param>
    /// <param name="fit">How small the objects get where the slide shrinks.</param>
    public void SetSlideSize(double width, double height, SlideFit fit = SlideFit.EnsureFit)
    {
        if (!(width is >= 72 and <= 4032 && height is >= 72 and <= 4032))
            throw new ArgumentOutOfRangeException(nameof(width), "A slide is 72 to 4032 points (1 to 56 inches) wide and high.");
        Edited(edit =>
        {
            var root = edit.Root(context.PresentationPart);
            var (wide, high) = ((long)Math.Round(width * Units.EmuPerPoint), (long)Math.Round(height * Units.EmuPerPoint));
            var (had, was) = (context.SlideWidth, context.SlideHeight);
            if ((wide, high) == (had, was))
                return;
            var size = root.Element(Ns.P + "sldSz");
            if (size == null)
            {
                size = new XElement(Ns.P + "sldSz");
                if (root.Element(Ns.P + "notesSz") is { } notes)
                    notes.AddBeforeSelf(size);
                else
                    root.Add(size);
            }
            size.SetAttributeValue("cx", wide);
            size.SetAttributeValue("cy", high);
            size.SetAttributeValue("type", (wide, high) switch { (9144000, 6858000) => "screen4x3", (9144000, 5143500) => "screen16x9", (9144000, 5715000) => "screen16x10", _ => null });
            var (across, down) = ((double)wide / had, (double)high / was);
            var factor = Math.Min(1, fit == SlideFit.EnsureFit ? Math.Min(across, down) : Math.Max(across, down));
            // The slides first, whose texts are measured by the masters as they were.
            foreach (var slide in slides)
            {
                var tree = TreeOf(edit.Root(slide.Part));
                if (tree == null)
                    continue;
                foreach (var shape in MarkupCompatibility.Shown(tree).Where(IsShape).ToList())
                {
                    if (HasPlace(shape))
                    {
                        var frame = Read(Transform(slide, shape));
                        var (w, h) = (frame.Width * factor, frame.Height * factor);
                        foreach (var twin in Twins(shape))
                            Write(twin, frame with { X = wide / 2.0 + (frame.X + frame.Width / 2 - had / 2.0) * factor - w / 2, Y = high / 2.0 + (frame.Y + frame.Height / 2 - was / 2.0) * factor - h / 2, Width = w, Height = h });
                    }
                    if (factor < 1)
                    {
                        foreach (var twin in Twins(shape))
                            Shrink(twin, factor);
                    }
                    Fit(edit, slide.Id, shape);
                }
            }
            foreach (var part in MastersAndLayouts())
            {
                var page = edit.Root(part);
                foreach (var shape in TreeOf(page) is { } tree ? MarkupCompatibility.Shown(tree).Where(IsShape).ToList() : [])
                {
                    foreach (var twin in Twins(shape))
                    {
                        if ((twin.Name.LocalName == "graphicFrame" ? twin.Element(Ns.P + "xfrm") : (twin.Element(Ns.P + "spPr") ?? twin.Element(Ns.P + "grpSpPr"))?.Element(Ns.A + "xfrm")) is { } transform)
                        {
                            foreach (var (piece, name, share) in new[] { ("off", "x", across), ("off", "y", down), ("ext", "cx", across), ("ext", "cy", down) })
                            {
                                if (transform.Element(Ns.A + piece) is { } element && element.Long(name) is { } value)
                                    element.SetAttributeValue(name, Whole(value * share));
                            }
                        }
                        if (factor < 1)
                            Shrink(twin, factor);
                    }
                }
                if (factor < 1 && page.Element(Ns.P + "txStyles") is { } styles)
                    Shrunk(styles, factor);
            }
        });
    }

    /// <summary>The number the first slide shows, from which the others count on: 1 if nothing else is said.</summary>
    /// <exception cref="ArgumentOutOfRangeException">The number is not one from 0 to 9999.</exception>
    public int FirstSlideNumber
    {
        get => context.Presentation.Root.Int("firstSlideNum") ?? 1;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 9999);
            Edited(edit =>
            {
                var root = edit.Root(context.PresentationPart);
                if (value == (root.Int("firstSlideNum") ?? 1))
                    return;
                root.SetAttributeValue("firstSlideNum", value == 1 ? null : value);
                // The numbers the slides keep as text count on with it.
                foreach (var (slide, number) in slides.Select((s, i) => (s, value + i)))
                {
                    if (!context.Load(slide.Part).Descendants(Ns.A + "fld").Any(f => f.Str("type") == "slidenum"))
                        continue;
                    foreach (var said in edit.Root(slide.Part).Descendants(Ns.A + "fld").Where(f => f.Str("type") == "slidenum").Elements(Ns.A + "t"))
                        said.Value = number.ToString(CultureInfo.InvariantCulture);
                }
            });
        }
    }

    /// <summary>The parts of the masters and of their layouts.</summary>
    IEnumerable<string> MastersAndLayouts() => MasterParts.SelectMany(m => package.Relationships(m).Where(r => r is { External: false } && r.Is("slideLayout") && package.Exists(r.Target)).Select(r => r.Target).Prepend(m)).Distinct(StringComparer.OrdinalIgnoreCase);

    /// <summary>The parts of the masters in their order.</summary>
    IReadOnlyList<string> MasterParts => [.. (context.Presentation.Root?.Element(Ns.P + "sldMasterIdLst")?.Elements(Ns.P + "sldMasterId") ?? [])
        .Select(m => m.Attribute(Ns.R + "id")?.Value is { } rid ? package.Relationship(context.PresentationPart, rid) : null).Where(r => r is { External: false } && package.Exists(r.Target)).Select(r => r!.Target)];

    /// <summary>Makes smaller what an object says of its text, and has it say what it took from elsewhere where that stays as large as it is.</summary>
    void Shrink(XElement shape, double factor)
    {
        foreach (var each in Everything(shape).Prepend(shape))
        {
            if (each.Name.LocalName == "sp" && each.Element(Ns.P + "txBody") is { } body)
            {
                var isPlaceholder = Placeholders.Ph(each) != null;
                Shrunk(body, factor);
                if (isPlaceholder)
                    continue;
                Said(body, factor, false);
                // Measured: the margins the shape says itself; those it leaves out stay the usual ones.
                foreach (var margin in (body.Element(Ns.A + "bodyPr")?.Attributes() ?? []).Where(a => a.Name.LocalName is "lIns" or "tIns" or "rIns" or "bIns").ToList())
                    margin.Value = Whole((body.Element(Ns.A + "bodyPr").Long(margin.Name.LocalName) ?? 0) * factor);
            }
            else if (each.Name.LocalName == "graphicFrame" && each.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Ns.A + "tbl") is { } table)
            {
                foreach (var column in table.Elements(Ns.A + "tblGrid").Elements(Ns.A + "gridCol"))
                    column.SetAttributeValue("w", Whole((column.Long("w") ?? 0) * factor));
                foreach (var row in table.Elements(Ns.A + "tr"))
                {
                    row.SetAttributeValue("h", Whole((row.Long("h") ?? 0) * factor));
                    foreach (var cell in row.Elements(Ns.A + "tc").Where(c => c.Bool("hMerge") != true && c.Bool("vMerge") != true))
                    {
                        if (cell.Element(Ns.A + "txBody") is { } text)
                        {
                            Shrunk(text, factor);
                            // Measured: letters that say no size are made smaller twice.
                            Said(text, factor * factor, true);
                            // Measured: the letters of tables get sizes of whole points.
                            foreach (var letters in text.Descendants().Where(e => e.Name.LocalName is "rPr" or "endParaRPr" && e.Attribute("sz") != null))
                                letters.SetAttributeValue("sz", Whole(Math.Round((letters.Long("sz") ?? 1800) / 100.0, MidpointRounding.AwayFromZero) * 100));
                        }
                        var look = cell.Element(Ns.A + "tcPr");
                        if (look == null)
                            cell.Add(look = new XElement(Ns.A + "tcPr"));
                        foreach (var (name, usual) in new[] { ("marL", 91440), ("marR", 91440), ("marT", 45720), ("marB", 45720) })
                            look.SetAttributeValue(name, Whole((look.Long(name) ?? usual) * factor));
                    }
                }
            }
        }
    }

    /// <summary>Makes the letters, the indents, the tabs and the spaces smaller a text or a style says itself.</summary>
    static void Shrunk(XElement text, double factor)
    {
        static void Less(XElement element, string name, double factor, long least)
        {
            if (element.Long(name) is { } value)
                element.SetAttributeValue(name, Whole(value > 0 ? Math.Max(least, value * factor) : value * factor));
        }
        foreach (var element in text.Descendants())
        {
            switch (element.Name.LocalName)
            {
                case "rPr" or "endParaRPr" or "defRPr":
                    Less(element, "sz", factor, 100);
                    break;
                case "spcPts" or "buSzPts":
                    Less(element, "val", factor, 0);
                    break;
                case "tab":
                    Less(element, "pos", factor, 0);
                    break;
                case "pPr" or "defPPr" or ['l', 'v', 'l', _, 'p', 'P', 'r']:
                    foreach (var name in new[] { "marL", "marR", "indent", "defTabSz" })
                        Less(element, name, factor, 0);
                    break;
            }
        }
    }

    /// <summary>Has the letters of a text say the size, made smaller, they had from the presentation's own style, which stays as it is.</summary>
    void Said(XElement body, double factor, bool isCell)
    {
        var list = body.Element(Ns.A + "lstStyle");
        foreach (var paragraph in body.Elements(Ns.A + "p"))
        {
            var level = $"lvl{Math.Clamp(paragraph.Element(Ns.A + "pPr").Long("lvl") ?? 0, 0, 8) + 1}pPr";
            if (list?.Element(Ns.A + level)?.Element(Ns.A + "defRPr")?.Attribute("sz") != null)
                continue;
            var usual = context.DefaultTextStyle?.Element(Ns.A + level)?.Element(Ns.A + "defRPr").Long("sz") ?? 1800;
            var runs = paragraph.Elements().Where(e => e.Name.LocalName is "r" or "fld" or "br").ToList();
            foreach (var run in runs)
            {
                var letters = run.Element(Ns.A + "rPr");
                if (letters == null)
                    run.AddFirst(letters = new XElement(Ns.A + "rPr"));
                if (letters.Attribute("sz") == null)
                    letters.SetAttributeValue("sz", Whole(usual * factor));
            }
            var end = paragraph.Element(Ns.A + "endParaRPr");
            if (end == null && (runs.Count == 0 || isCell && runs.Count == 0))
                paragraph.Add(end = new XElement(Ns.A + "endParaRPr"));
            if (end != null && end.Attribute("sz") == null)
                end.SetAttributeValue("sz", Whole(usual * factor));
        }
    }
}
