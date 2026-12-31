using System.Globalization;
using System.Security;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing;
using SmartArtLib = FreeSlate.Pptx.SmartArt.Library;
using SmartArtOutput = FreeSlate.Pptx.SmartArt.Output;

namespace FreeSlate.Editor.Asking;

/// <summary>
/// SmartArt as the notation writes it (see Prompt): a fenced block ```smartart layout=cycle colors=accent1 style=simple1
/// holding its points as "- " lines, two spaces deeper for a point's subpoints. Kept as Word keeps one, in definitions of
/// our own: one of 159 layouts (see <see cref="SmartArtLib"/>, named as Word names its layouts of the same meaning), 38
/// color schemes (or a fixed hue) and 14 QuickStyles, a data model with presentation points (pres, presOf, presParOf) and
/// the dsp:dataModelExt link, and the drawing (drawing1.xml) laid out with the document's theme and fonts. Word opens and
/// edits it like a SmartArt of its own. Read back losslessly as the block it was written as (see Block).
/// </summary>
static class SmartArts
{
    const double EmuPerPoint = 12700;
    const string LegacyUrn = "urn:freeslate.app/smartart/";
    const string HueUrn = "urn:freeslate.app/forma/colors/";
    const string DrawingKey = "__dgm_drawing__";
    static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace Numbering = "http://schemas.microsoft.com/office/drawing/2016/11/diagram";

    static readonly Dictionary<string, string> DefaultColorMap = new(StringComparer.Ordinal)
    {
        ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2",
        ["accent1"] = "accent1", ["accent2"] = "accent2", ["accent3"] = "accent3", ["accent4"] = "accent4",
        ["accent5"] = "accent5", ["accent6"] = "accent6", ["hlink"] = "hlink", ["folHlink"] = "folHlink",
    };

    /// <summary>Short aliases of layouts by their names (all 159 names are also accepted directly).</summary>
    static readonly Dictionary<string, string> LayoutAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["list"] = "vList2",
        ["columns"] = "hList1",
        ["table-list"] = "hList1",
        ["horizontal-list"] = "hList1",
        ["blocks"] = "default",
        ["grid"] = "default",
        ["tiles"] = "default",
        ["process"] = "process1",
        ["flow"] = "process1",
        ["steps"] = "process2",
        ["vertical"] = "process2",
        ["vertical-process"] = "process2",
        ["down"] = "process2",
        ["chevrons"] = "chevron1",
        ["bending"] = "bProcess3",
        ["snake"] = "bProcess3",
        ["bending-process"] = "bProcess3",
        ["rows"] = "bProcess3",
        ["stairs"] = "StepUpProcess",
        ["staircase"] = "StepUpProcess",
        ["step-up"] = "StepUpProcess",
        ["rising"] = "StepUpProcess",
        ["timeline"] = "hProcess11",
        ["time-line"] = "hProcess11",
        ["milestones"] = "hProcess11",
        ["history"] = "hProcess11",
        ["cycle"] = "cycle2",
        ["circle"] = "cycle2",
        ["loop"] = "cycle2",
        ["radial"] = "radial1",
        ["hub"] = "radial1",
        ["center"] = "radial1",
        ["centre"] = "radial1",
        ["venn"] = "venn1",
        ["overlap"] = "venn1",
        ["overlapping"] = "venn1",
        ["equation"] = "equation1",
        ["sum"] = "equation1",
        ["plus"] = "equation1",
        ["target"] = "target1",
        ["rings"] = "target1",
        ["concentric"] = "target1",
        ["bullseye"] = "target1",
        ["nested"] = "target1",
        ["gears"] = "gear1",
        ["gear"] = "gear1",
        ["cogs"] = "gear1",
        ["cogwheels"] = "gear1",
        ["opposing"] = "arrow4",
        ["versus"] = "arrow4",
        ["vs"] = "arrow4",
        ["opposites"] = "arrow4",
        ["contrast"] = "arrow4",
        ["matrix"] = "matrix2",
        ["quadrants"] = "matrix2",
        ["2x2"] = "matrix2",
        ["titledmatrix"] = "matrix1",
        ["titled-matrix"] = "matrix1",
        ["pyramid"] = "pyramid1",
        ["inverted"] = "pyramid3",
        ["inverted-pyramid"] = "pyramid3",
        ["org"] = "orgChart1",
        ["organization"] = "orgChart1",
        ["organisation"] = "orgChart1",
        ["orgchart"] = "orgChart1",
        ["org-chart"] = "orgChart1",
        ["hierarchy"] = "hierarchy1",
        ["tree"] = "hierarchy2",
        ["mindmap"] = "hierarchy2",
        ["mind-map"] = "hierarchy2",
        ["horizontal-tree"] = "hierarchy2",
        ["horizontal"] = "HorizontalMultiLevelHierarchy",
        ["horizontal-hierarchy"] = "HorizontalMultiLevelHierarchy",
        ["horizontal-org"] = "HorizontalMultiLevelHierarchy",
        ["hexagons"] = "AlternatingHexagons",
        ["hexagon"] = "AlternatingHexagons",
        ["honeycomb"] = "AlternatingHexagons",
        ["trapezoids"] = "hList6",
        ["trapezoid"] = "hList6",
        ["trapezoid-list"] = "hList6",
        ["table"] = "hierarchy4",
        ["table-hierarchy"] = "hierarchy4",
        ["header-columns"] = "hierarchy4",
        ["vchevrons"] = "chevron2",
        ["vertical-chevrons"] = "chevron2",
        ["chevron-list"] = "chevron2",
        ["arrowprocess"] = "hProcess3",
        ["arrow-process"] = "hProcess3",
        ["process-arrow"] = "hProcess3",
        ["upward"] = "arrow2",
        ["upward-arrow"] = "arrow2",
        ["growth"] = "arrow2",
        ["continuouscycle"] = "cycle3",
        ["continuous-cycle"] = "cycle3",
        ["ring"] = "cycle3",
        ["segments"] = "cycle8",
        ["segmented"] = "cycle8",
        ["donut"] = "cycle8",
        ["doughnut"] = "cycle8",
        ["pie"] = "chart3",
        ["pie-chart"] = "chart3",
        ["slices"] = "chart3",
        ["linearvenn"] = "venn3",
        ["linear-venn"] = "venn3",
        ["chain"] = "venn3",
        ["funnel"] = "funnel1",
        ["converging"] = "radial4",
        ["converge"] = "radial4",
        ["converging-radial"] = "radial4",
        ["inward"] = "radial4",
        ["diverging"] = "radial5",
        ["diverge"] = "radial5",
        ["diverging-radial"] = "radial5",
        ["outward"] = "radial5",
        ["plusminus"] = "PlusandMinus",
        ["pros-cons"] = "PlusandMinus",
        ["pros-and-cons"] = "PlusandMinus",
        ["plus-minus"] = "PlusandMinus",
        ["pro-contra"] = "PlusandMinus",
        ["balance"] = "balance1",
        ["scales"] = "balance1",
    };

    /// <summary>The common short layout aliases promoted in the prompt.</summary>
    public static readonly string[] Layouts = ["list", "columns", "blocks", "process", "steps", "chevrons", "bending", "stairs", "timeline", "cycle", "radial", "venn",
        "equation", "target", "gears", "opposing", "matrix", "titledmatrix", "pyramid", "inverted", "org", "tree", "hexagons", "trapezoids", "table", "vchevrons", "arrowprocess",
        "upward", "continuouscycle", "segments", "pie", "linearvenn", "funnel", "converging", "diverging", "plusminus", "horizontal", "balance"];

    /// <summary>Short aliases of the color schemes.</summary>
    static readonly Dictionary<string, string> ColorAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["default"] = "accent1_2",
        ["theme"] = "accent1_2",
        ["mono"] = "accent0_2",
        ["accent0"] = "accent0_2",
        ["accent1"] = "accent1_2",
        ["accent2"] = "accent2_2",
        ["accent3"] = "accent3_2",
        ["accent4"] = "accent4_2",
        ["accent5"] = "accent5_2",
        ["accent6"] = "accent6_2",
        ["colorful"] = "colorful1",
    };

    /// <summary>Fixed hues (sRGB), which take the place of the theme's first accent in the color scheme accent1_2.</summary>
    static readonly Dictionary<string, string> Hues = new(StringComparer.OrdinalIgnoreCase)
    {
        ["blue"] = "2F6DB5",
        ["green"] = "4C9A5F",
        ["orange"] = "E07B39",
        ["violet"] = "8C5BB8",
        ["rose"] = "C8484B",
        ["teal"] = "2A9DA8",
        ["gray"] = "6B7280",
        ["grey"] = "6B7280",
    };

    /// <summary>Friendly aliases of the 14 QuickStyles.</summary>
    static readonly Dictionary<string, string> StyleAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["default"] = "simple1",
        ["flat"] = "simple1",
        ["simple"] = "simple1",
        ["outline"] = "simple2",
        ["whiteoutline"] = "simple2",
        ["subtle"] = "simple3",
        ["moderate"] = "simple4",
        ["intense"] = "simple5",
        ["polished"] = "3d1",
        ["inset"] = "3d2",
        ["cartoon"] = "3d3",
        ["powder"] = "3d4",
        ["brick"] = "3d5",
        ["flatscene"] = "3d6",
        ["metallic"] = "3d7",
        ["sunset"] = "3d8",
        ["birdseye"] = "3d9",
    };

    /// <summary>A point and its subpoints, its text in the notation's pieces, and whether it is an org chart assistant (type="asst").</summary>
    sealed record Item(IReadOnlyList<Notation.Piece> Pieces, List<Item> Children, bool Assistant = false)
    {
        public string Plain => string.Concat(Pieces.OfType<Notation.Run>().Select(r => r.Text));
    }

    /// <summary>Resolves a layout name or alias to its definition, or null.</summary>
    static SmartArtLib.Definition? ResolveLayout(string raw)
    {
        var key = raw.Trim();
        if (LayoutAliases.TryGetValue(key, out var mapped))
            key = mapped;
        return SmartArtLib.Layout(key);
    }

    /// <summary>Resolves a color name (one of the 38 schemes, an alias, or a fixed hue) to its definition, or null.</summary>
    static SmartArtLib.Definition? ResolveColors(string? raw)
    {
        var key = string.IsNullOrWhiteSpace(raw) ? "accent1_2" : raw.Trim();
        if (ColorAliases.TryGetValue(key, out var mapped))
            key = mapped;
        return SmartArtLib.Colors(key) ?? (Hues.TryGetValue(key, out var hex) ? HueColors(key.ToLowerInvariant(), hex) : null);
    }

    /// <summary>
    /// The color scheme accent1_2 with a fixed hue for the theme's accent, under a name of its own: Office takes schemes of
    /// one id for the same. The faces take the hue as it is, where the scheme's are a quarter darker than the accent, and
    /// the other shades follow them.
    /// </summary>
    static SmartArtLib.Definition? HueColors(string hue, string hex)
    {
        if (SmartArtLib.Colors("accent1_2") is not { } template)
            return null;
        var colors = template.Parse();
        colors.SetAttributeValue("uniqueId", HueUrn + hue);
        foreach (var color in colors.Descendants(A + "schemeClr").Where(e => (string?)e.Attribute("val") == "accent1").ToList())
        {
            var changes = color.Elements().Select(e => new XElement(e)).ToList();
            if (!changes.Any(e => e.Name == A + "lumOff") && changes.Find(e => e.Name == A + "lumMod") is { } shade && (int?)shade.Attribute("val") is { } value)
                shade.SetAttributeValue("val", value * 4 / 3);
            changes.RemoveAll(e => e.Name == A + "lumMod" && (int?)e.Attribute("val") == 100000);
            color.ReplaceWith(new XElement(A + "srgbClr", new XAttribute("val", hex), changes));
        }
        return new(hue, HueUrn + hue, HueUrn + hue, template.Category, Bytes(colors));
    }

    /// <summary>Resolves a QuickStyle name or alias to its definition, or null.</summary>
    static SmartArtLib.Definition? ResolveStyle(string? raw)
    {
        var key = string.IsNullOrWhiteSpace(raw) ? "simple1" : raw.Trim();
        if (StyleAliases.TryGetValue(key, out var mapped))
            key = mapped;
        return SmartArtLib.Style(key);
    }

    /// <summary>A SmartArt made at a place (see Markup.Made): its drawing's run in a line of its own (or floating) and its five Word parts.</summary>
    public static Markup.Made Of(Notation.Fenced block, Markup.Place place)
    {
        var settings = block.Settings;
        var layoutSetting = settings.GetValueOrDefault("layout") ?? settings.GetValueOrDefault("type") ?? "list";
        if (ResolveLayout(layoutSetting) is not { } layout)
            return new("", [], [], Problem: $"layout={layoutSetting} is none of the SmartArt layouts (common: {string.Join(", ", Layouts)}).");
        var colorSetting = settings.GetValueOrDefault("colors") ?? settings.GetValueOrDefault("color");
        if (ResolveColors(colorSetting) is not { } colorsDef)
            return new("", [], [], Problem: $"colors={colorSetting} is not a recognized SmartArt color scheme (e.g. accent1..accent6, colorful, accent1_1..accent6_5, colorful1..5, or blue/green/orange/violet/rose/teal/gray).");
        var styleSetting = settings.GetValueOrDefault("style") ?? settings.GetValueOrDefault("quickstyle");
        if (ResolveStyle(styleSetting) is not { } style)
            return new("", [], [], Problem: $"style={styleSetting} is not a recognized SmartArt QuickStyle (simple1..simple5, 3d1..3d9, or flat/outline/subtle/moderate/intense/polished/inset/cartoon/powder/brick/flatscene/metallic/sunset/birdseye).");

        var items = Items(block.Body);
        if (items.Count == 0)
            return new("", [], [], Problem: "A smartart block holds its points as lines \"- point\", two spaces deeper for subpoints (\"  - subpoint\").");

        // Layouts of one point with the others under it: flat lists ("- Center\n- A\n- B") are taken like nested ones
        // ("- Center\n  - A\n  - B"), those of the table of levels where its first point has none under it.
        if (items.Count > 1 && (SingleRoot.Contains(layout.Name) || layout.Name == "hierarchy4" && items[0].Children.Count == 0))
        {
            var root = items[0];
            root.Children.AddRange(items.Skip(1));
            items = [root];
        }

        var width = Math.Clamp(Markup.Length(settings.GetValueOrDefault("width"), place.TextWidth) ?? place.TextWidth, 72, place.TextWidth);
        var height = Markup.Length(settings.GetValueOrDefault("height"), place.TextWidth) ?? Height(layout, items, width);
        var (cx, cy) = ((long)Math.Round(width * EmuPerPoint), (long)Math.Round(height * EmuPerPoint));
        var alt = settings.GetValueOrDefault("alt") ?? settings.GetValueOrDefault("description") ?? string.Join(", ", items.Select(i => i.Plain));

        var (layoutXml, colorsXml, styleXml) = (layout.Parse(), colorsDef.Parse(), style.Parse());
        var rawData = DataModel(layout, colorsDef, style, items, Numbers(layoutXml));
        var drawingToken = "{" + DrawingKey + "}";
        var (enrichedData, drawingXml) = place.SmartArtLayout != null
            ? place.SmartArtLayout(layoutXml, rawData, colorsXml, styleXml, width, height, drawingToken)
            : SmartArtOutput.BuildDrawing(layoutXml, rawData, colorsXml, styleXml, width, height,
                new ColorContext(Theme.WordDefault(), DefaultColorMap), measure: null, drawingToken);

        var run = $"<w:r><w:rPr><w:noProof/></w:rPr><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/>"
            + $"<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:docPr id=\"1\" name=\"SmartArt\" descr=\"{Escape(alt)}\"/><wp:cNvGraphicFramePr/>"
            + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\">"
            + "<dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" r:dm=\"{data}\" r:lo=\"{layout}\" r:qs=\"{style}\" r:cs=\"{colors}\"/>"
            + "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        const string Types = "application/vnd.openxmlformats-officedocument.drawingml.";
        NewPart[] parts =
        [
            new("data", "/word/diagrams/data1.xml", Types + "diagramData+xml", Relationships + "diagramData", Bytes(enrichedData))
            {
                References = [DrawingKey],
            },
            new("layout", "/word/diagrams/layout1.xml", Types + "diagramLayout+xml", Relationships + "diagramLayout", layout.Xml),
            new("style", "/word/diagrams/quickStyle1.xml", Types + "diagramStyle+xml", Relationships + "diagramQuickStyle", style.Xml),
            new("colors", "/word/diagrams/colors1.xml", Types + "diagramColors+xml", Relationships + "diagramColors", colorsDef.Xml),
            new(DrawingKey, "/word/diagrams/drawing1.xml", "application/vnd.ms-office.drawingml.diagramDrawing+xml",
                "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", Bytes(drawingXml)),
        ];
        return Markup.Placed(run, parts, settings, place);
    }

    /// <summary>Layouts that show one top point only, the others under it.</summary>
    static readonly HashSet<string> SingleRoot = new(StringComparer.OrdinalIgnoreCase)
    {
        "CircleRelationship", "hList3", "matrix1", "radial1", "radial3", "radial4", "radial5", "radial6", "RadialCluster",
    };

    static string Escape(string text) => SecurityElement.Escape(text) ?? "";

    static byte[] Bytes(XElement root) =>
        Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + root.ToString(SaveOptions.DisableFormatting));

    /// <summary>The points of a block's body: "- ", "* " or "+ " lines (a line without a mark is a point too), nested by their indent.</summary>
    static List<Item> Items(string body)
    {
        var top = new List<Item>();
        var open = new List<(int Indent, Item Item)>();
        foreach (var raw in body.Replace("\r", "", StringComparison.Ordinal).Split('\n'))
        {
            if (raw.Trim().Length == 0)
                continue;
            var indent = raw.Length - raw.TrimStart(' ', '\t').Length + raw.TakeWhile(c => c is ' ' or '\t').Count(c => c == '\t') * 3;
            var text = raw.Trim();
            if (text.Length > 1 && text[0] is ('-' or '*' or '+') && text[1] == ' ')
                text = text[2..].Trim();
            var assistant = false;
            if (text.StartsWith("[assistant] ", StringComparison.OrdinalIgnoreCase))
            {
                assistant = true;
                text = text[12..].Trim();
            }
            else if (text.StartsWith("[asst] ", StringComparison.OrdinalIgnoreCase))
            {
                assistant = true;
                text = text[7..].Trim();
            }
            if (text.Length == 0)
                continue;
            var item = new Item(Notation.Inline(text, null), [], assistant);
            while (open.Count > 0 && open[^1].Indent >= indent)
                open.RemoveAt(open.Count - 1);
            if (open.Count == 0)
                top.Add(item);
            else
                open[^1].Item.Children.Add(item);
            open.Add((indent, item));
        }
        return top;
    }

    /// <summary>
    /// The diagram's default height for its width when the block gives none: by the layout's geometry, so that shapes keep
    /// natural proportions and texts a legible size.
    /// </summary>
    static double Height(SmartArtLib.Definition layout, List<Item> items, double width)
    {
        var n = Math.Max(1, items.Count);
        var deeper = items.Any(i => i.Children.Count > 0);
        double Clamp(double h) => Math.Clamp(h, 54, Math.Max(54, width * 0.78));
        switch (layout.Name.ToLowerInvariant())
        {
            case "process1" or "process3" or "process4" or "process5" or "lprocess1" or "lprocess2" or "lprocess3":
            {
                var box = width / (n + (n - 1) * 0.26);
                return Clamp(box * 0.66 * (deeper ? 1.6 : 1) * 1.06);
            }
            case "chevron1" or "hchevron3":
                return Clamp(Math.Max(width * 0.24, width / (n - 0.08 * (n - 1)) * 0.50 * (deeper ? 1.5 : 1)));
            case "cycle1" or "cycle2" or "cycle5" or "cycle6" or "cycle7":
                return Clamp(width * (n <= 2 ? 0.45 : n == 3 ? 0.55 : 0.62));
            case "cycle3" or "cycle4":
                return Clamp(width * (n <= 5 ? 0.56 : 0.62));
            case "cycle8" or "chart3":
                return Clamp(width * (n <= 5 ? 0.52 : 0.58));
            case "radial1" or "radial2" or "radial3" or "radial6" or "radialcluster":
                return Clamp(width * 0.62);
            case "radial4" or "radial5":
                return Clamp(width * 0.56);
            case "venn1" or "venn2":
                return Clamp(width * (n <= 2 ? 0.5 : 0.6));
            case "venn3":
                return Clamp(width / (n - 0.29 * (n - 1)) * 1.02);
            case "pyramid1" or "pyramid2" or "pyramid3" or "pyramid4":
                return Clamp(Math.Clamp(n * 42.0, 145, 270));
            case "process2" or "vprocess5" or "vlist5" or "vlist6":
            {
                var bar = width * 0.8 * 0.16;
                var stage = Math.Max(bar, items.Max(i => 26 + i.Children.Sum(c => Lines(c, width * 0.8)) * 13.0));
                return Clamp(n * stage + (n - 1) * bar * 0.55 + 2);
            }
            case "equation1" or "equation2":
            {
                var term = width / (n + (n - 1) * 0.52);
                return Clamp(Math.Min(term, width * 0.34));
            }
            case "bprocess2" or "bprocess3" or "bprocess4":
            {
                var columns = n <= 3 ? n : n <= 6 ? 3 : 4;
                var rows = (n + columns - 1) / columns;
                var stage = width / (columns + (columns - 1) * 0.28);
                return Clamp(rows * stage * 0.6 + (rows - 1) * stage * 0.28 + 4);
            }
            case "stepupprocess" or "stepdownprocess":
            {
                var step = width / (n + (n - 1) * 0.06);
                return Clamp(step * 0.7 * (1 + 0.45 * (n - 1)) + 2);
            }
            case "hprocess11" or "hprocess6" or "circleaccenttimeline" or "bullettimeline" or "bullettimelineinverted" or "numbereddotshorizontal" or "smalldotshorizontal":
            {
                var column = width / n;
                var above = items.Max(i => Lines(i, column * 13 / 15)) * 18 + 10;
                var below = items.Max(i => i.Children.Sum(c => Lines(c, column))) * 15 + 10;
                return Clamp(Math.Max(width * 0.36, Math.Max(above, below) / 0.43));
            }
            case "hprocess10":
                return Clamp(Math.Max(width * 0.48, 120 + items.Max(i => i.Children.Sum(c => Lines(c, width / n))) * 18));
            case "target1" or "target2" or "target3":
                return Clamp(n == 1 ? 130 : 120 + 38 * n);
            case "gear1":
                return Clamp(n == 1 ? 160 : 230);
            case "arrow4" or "opposingideas":
                return Clamp(Math.Max(110, (26 + items.Max(i => i.Children.Sum(c => Lines(c, width / 2 - 60))) * 15) / 0.7 + 10));
            case "balance1":
                return Clamp(width * 0.56);
            case "matrix1" or "matrix2" or "matrix3":
                return Clamp(width * 0.64);
            case "hlist1" or "hlist2" or "hlist3" or "hlist7" or "hlist9":
                return Clamp(Math.Max(130, 26 + items.Max(i => i.Children.Sum(c => Lines(c, width / Math.Max(1, n)))) * 18 + 30));
            case "hlist6":
            {
                var lines = items.Max(i => i.Children.Sum(c => Lines(c, width / n)));
                return Clamp(deeper ? Math.Max(width * 0.34, 70 + lines * 16) : width * 0.28);
            }
            case "orgchart1" or "hierarchy1" or "hierarchy3" or "hierarchy5" or "hierarchy6" or "nameandtitleorganizationalchart" or "halfcircleorganizationchart":
            {
                var depth = Depth(items);
                var breadth = Math.Max(1, Breadth(items));
                return Clamp(Math.Min(width * 0.75, depth * Math.Min(width / breadth * 0.6, 62) * 1.45 + 16));
            }
            case "hierarchy2" or "horizontalorganizationchart" or "horizontalmultilevelhierarchy":
                return Clamp(Math.Min(width * 0.75, Math.Max(1, Breadth(items)) * 38 + 20));
            case "hierarchy4":
            {
                var cols = Math.Max(1, items[0].Children.Count);
                var lines = items[0].Children.Select(i => i.Children.Sum(c => Lines(c, width / cols))).DefaultIfEmpty(0).Max();
                return Clamp(Math.Max(width * 0.38, 116 + lines * 16));
            }
            case "default" or "blist2":
            {
                var columns = n <= 4 ? n : n <= 6 || n == 9 ? 3 : 4;
                var rows = (n + columns - 1) / columns;
                var box = width / (columns + (columns - 1) * 0.08);
                return Clamp((rows * box * 0.62 + (rows - 1) * box * 0.08) * (deeper ? 1.15 : 1));
            }
            case "funnel1":
                return Clamp(width / 1.6);
            case "arrow2":
                return Clamp(width / 1.85);
            case "alternatinghexagons" or "hexagoncluster":
                return Clamp(width * 0.52);
            case "hprocess3":
            {
                var lines = items.Max(i => i.Children.Sum(c => Lines(c, width * 0.8 / n)));
                return Clamp(Math.Max(width * 0.3, (30 + 15 * lines) / 0.6));
            }
            case "chevron2":
                return Clamp(deeper ? n * width * 0.135 : n * width * 0.085);
            case "plusandminus":
                return Clamp(95 + items.Max(i => i.Children.Sum(c => Lines(c, width / 2 - 20))) * 24);
            case "vlist2" or "vlist3" or "vlist4" or "list1":
            {
                var height = 0.0;
                foreach (var item in items)
                    height += 32 + (item.Children.Count > 0 ? 6 + item.Children.Sum(c => Lines(c, width)) * 16 : 6);
                return Clamp(height + 10);
            }
            default:
                return layout.Category switch
                {
                    "cycle" or "matrix" or "pyramid" => Clamp(width * 0.62),
                    "hierarchy" => Clamp(Math.Min(width * 0.72, Math.Max(140, Depth(items) * 65.0))),
                    "relationship" => Clamp(width * 0.56),
                    "process" or "timeline" => Clamp(width * 0.42),
                    _ => Clamp(width * 0.52),
                };
        }
    }

    /// <summary>How many levels deep the points go.</summary>
    static int Depth(List<Item> items) => items.Count == 0 ? 0 : 1 + items.Max(i => Depth(i.Children));

    /// <summary>The most points on one level of the tree.</summary>
    static int Breadth(List<Item> items)
    {
        var most = 0;
        for (var level = items; level.Count > 0; level = level.SelectMany(i => i.Children).ToList())
            most = Math.Max(most, level.Count);
        return most;
    }

    /// <summary>The lines a subpoint and its own take in a list as wide as given (about 13-point text).</summary>
    static int Lines(Item item, double width) =>
        Math.Max(1, (int)Math.Ceiling(item.Plain.Length * 6.4 / Math.Max(40, width - 40))) + item.Children.Sum(c => Lines(c, width));

    /// <summary>
    /// The numbers a layout has Office write behind its top points, into the transitions' texts ([MS-ODRAWXML] 2.28), by a
    /// point's place among them; null where it numbers none.
    /// </summary>
    static Func<int, string>? Numbers(XElement layout)
    {
        var level = layout.Descendants(Numbering + "autoBuNodeInfo").FirstOrDefault(i => (int?)i.Attribute("lvl") == 1 && (string?)i.Attribute("ptType") == "sibTrans");
        if (level?.Element(Numbering + "buPr") is not { } number)
            return null;
        var format = (string?)number.Attribute("leadZeros") is "1" or "true" ? "00" : "0";
        return place => (string?)number.Attribute("prefix") + (place + 1).ToString(format, CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// The data model as Word keeps it: the document point naming the layout, QuickStyle and color definition by their ids,
    /// a point for each item with runs that take the theme's font, and parent and sibling transitions with parOf connections.
    /// Presentation points (pres, presOf, presParOf) and dsp:dataModelExt are appended by <see cref="SmartArtOutput.BuildDrawing"/>.
    /// </summary>
    static XElement DataModel(SmartArtLib.Definition layout, SmartArtLib.Definition colors, SmartArtLib.Definition style, List<Item> items, Func<int, string>? numbers)
    {
        static string Id() => "{" + Guid.NewGuid().ToString("D").ToUpperInvariant() + "}";
        var language = CultureInfo.CurrentCulture.Name is { Length: > 0 } name ? name : "en-US";
        var points = new XElement(Dgm + "ptLst");
        var connections = new XElement(Dgm + "cxnLst");
        XElement Text(XElement paragraph) => new(Dgm + "t", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), paragraph);
        XElement Empty() => Text(new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", language))));
        var document = Id();
        points.Add(new XElement(Dgm + "pt", new XAttribute("modelId", document), new XAttribute("type", "doc"),
            new XElement(Dgm + "prSet",
                new XAttribute("loTypeId", layout.UniqueId), new XAttribute("loCatId", layout.Category),
                new XAttribute("qsTypeId", style.UniqueId), new XAttribute("qsCatId", style.Category),
                new XAttribute("csTypeId", colors.UniqueId), new XAttribute("csCatId", colors.Category),
                new XAttribute("phldr", "0")),
            new XElement(Dgm + "spPr"), Empty()));
        void Add(string parent, Item item, int order)
        {
            var (node, before, after, connection) = (Id(), Id(), Id(), Id());
            var point = new XElement(Dgm + "pt", new XAttribute("modelId", node));
            if (item.Assistant)
                point.Add(new XAttribute("type", "asst"));
            point.Add(new XElement(Dgm + "prSet", new XAttribute("phldrT", "[Text]")), new XElement(Dgm + "spPr"), Text(Paragraph(item.Pieces, language)));
            points.Add(point);
            var number = parent == document ? numbers?.Invoke(order) : null;
            foreach (var (type, id, text) in new[] { ("parTrans", before, null), ("sibTrans", after, number) })
                points.Add(new XElement(Dgm + "pt", new XAttribute("modelId", id), new XAttribute("type", type), new XAttribute("cxnId", connection),
                    new XElement(Dgm + "prSet"), new XElement(Dgm + "spPr"),
                    text == null ? Empty() : Text(new XElement(A + "p", new XElement(A + "r", new XElement(A + "rPr", new XAttribute("lang", language)), new XElement(A + "t", text))))));
            connections.Add(new XElement(Dgm + "cxn", new XAttribute("modelId", connection), new XAttribute("srcId", parent), new XAttribute("destId", node),
                new XAttribute("srcOrd", order), new XAttribute("destOrd", 0), new XAttribute("parTransId", before), new XAttribute("sibTransId", after)));
            for (var k = 0; k < item.Children.Count; k++)
                Add(node, item.Children[k], k);
        }
        for (var k = 0; k < items.Count; k++)
            Add(document, items[k], k);
        return new XElement(Dgm + "dataModel", new XAttribute(XNamespace.Xmlns + "dgm", Dgm.NamespaceName), new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName),
            points, connections, new XElement(Dgm + "bg"), new XElement(Dgm + "whole"));
    }

    /// <summary>A point's text as a Word SmartArt paragraph: inherits the theme's minor font cleanly, keeping bold/italic emphasis.</summary>
    static XElement Paragraph(IReadOnlyList<Notation.Piece> pieces, string language)
    {
        var paragraph = new XElement(A + "p");
        foreach (var piece in pieces)
        {
            if (piece is not Notation.Run { Text.Length: > 0 } run)
                continue;
            var rPr = new XElement(A + "rPr", new XAttribute("lang", language));
            if (run.Style == "Important")
                rPr.Add(new XAttribute("b", 1));
            else if (run.Style is "Emphasized" or "Term" or "Quotation")
                rPr.Add(new XAttribute("i", 1));
            paragraph.Add(new XElement(A + "r", rPr, new XElement(A + "t", run.Text)));
        }
        if (!paragraph.HasElements)
            paragraph.Add(new XElement(A + "endParaRPr", new XAttribute("lang", language)));
        return paragraph;
    }

    /// <summary>
    /// A SmartArt read back as the notation writes it (see Of), our own or one of Word's: the name of its layout, color
    /// scheme and QuickStyle, its size and its points in order; null where the data model does not read.
    /// </summary>
    public static string? Block(byte[] data, byte[]? layout, DrawingFormatting? drawing)
    {
        XElement model;
        XElement? definition = null;
        try
        {
            model = XElement.Parse(Encoding.UTF8.GetString(data).TrimStart('\uFEFF'));
            if (layout != null)
                definition = XElement.Parse(Encoding.UTF8.GetString(layout).TrimStart('\uFEFF'));
        }
        catch (XmlException)
        {
            return null;
        }
        XNamespace d = model.Name.Namespace;
        var points = model.Element(d + "ptLst")?.Elements(d + "pt").ToList() ?? [];
        var document = points.FirstOrDefault(p => (string?)p.Attribute("type") == "doc");
        if (document == null)
            return null;
        var prSet = document.Element(d + "prSet");
        var layoutId = (string?)prSet?.Attribute("loTypeId") ?? (string?)definition?.Attribute("uniqueId") ?? "";
        var name = SmartArtLib.Layout(layoutId)?.Name
            ?? (layoutId.StartsWith(LegacyUrn + "layout/", StringComparison.Ordinal) && ResolveLayout(layoutId[(LegacyUrn.Length + 7)..]) is { } legacy ? legacy.Name : null)
            ?? Nearest(layoutId, definition);
        var settings = new List<string> { "layout=" + name };
        var colorsId = (string?)prSet?.Attribute("csTypeId") ?? "";
        if (SmartArtLib.Colors(colorsId) is { } colorDef && !colorDef.Name.Equals("accent1_2", StringComparison.OrdinalIgnoreCase))
            settings.Add("colors=" + colorDef.Name);
        else if (Hues.ContainsKey(colorsId[(colorsId.LastIndexOf('/') + 1)..]))
            settings.Add("colors=" + colorsId[(colorsId.LastIndexOf('/') + 1)..]);
        else if (colorsId.StartsWith(LegacyUrn + "colors/", StringComparison.Ordinal) && colorsId[(LegacyUrn.Length + 7)..] is { Length: > 0 } legacyColors)
            settings.Add("colors=" + legacyColors);
        var styleId = (string?)prSet?.Attribute("qsTypeId") ?? "";
        if (SmartArtLib.Style(styleId) is { } styleDef && !styleDef.Name.Equals("simple1", StringComparison.OrdinalIgnoreCase))
            settings.Add("style=" + styleDef.Name);
        if (drawing?.Width is { } width)
            settings.Add("width=" + (width / 72 * 2.54).ToString("0.#", CultureInfo.InvariantCulture) + "cm");
        if (drawing?.Height is { } height)
            settings.Add("height=" + (height / 72 * 2.54).ToString("0.#", CultureInfo.InvariantCulture) + "cm");
        var byId = points.Where(p => (string?)p.Attribute("modelId") != null).GroupBy(p => (string)p.Attribute("modelId")!).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        var children = (model.Element(d + "cxnLst")?.Elements(d + "cxn") ?? [])
            .Where(c => (string?)c.Attribute("type") is null or "parOf")
            .GroupBy(c => (string?)c.Attribute("srcId") ?? "", StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.OrderBy(c => (int?)c.Attribute("srcOrd") ?? 0).Select(c => (string?)c.Attribute("destId") ?? "").ToList(), StringComparer.Ordinal);
        var lines = new StringBuilder();
        void Write(string id, int depth)
        {
            if (depth > 6 || !byId.TryGetValue(id, out var point) || (string?)point.Attribute("type") is "parTrans" or "sibTrans" or "pres")
                return;
            var text = new StringBuilder();
            foreach (var run in point.Element(d + "t")?.Descendants(A + "r") ?? [])
            {
                var value = Marked(string.Concat(run.Elements(A + "t").Select(t => t.Value)));
                var rPr = run.Element(A + "rPr");
                text.Append((string?)rPr?.Attribute("b") is "1" or "true" ? $"**{value}**" : (string?)rPr?.Attribute("i") is "1" or "true" ? $"*{value}*" : value);
            }
            var prefix = (string?)point.Attribute("type") == "asst" ? "[assistant] " : "";
            lines.Append(new string(' ', depth * 2)).Append("- ").Append(prefix).Append(text.ToString().Trim()).Append('\n');
            foreach (var child in children.GetValueOrDefault(id) ?? [])
                Write(child, depth + 1);
        }
        foreach (var top in children.GetValueOrDefault((string)document.Attribute("modelId")!) ?? [])
            Write(top, 0);
        return "```smartart " + string.Join(" ", settings) + "\n" + lines + "```";
    }

    /// <summary>Text as the notation reads it: its marks' characters escaped (see Reading).</summary>
    static string Marked(string text)
    {
        var marked = new StringBuilder(text.Length);
        foreach (var c in text)
            marked.Append(c is '*' or '_' or '{' or '}' or '[' or ']' or '|' or '`' or '\\' or '<' or '$' ? "\\" + c : c.ToString());
        return marked.ToString();
    }

    /// <summary>Fallback mapping for unknown third-party layout URNs by name fragment or category.</summary>
    static string Nearest(string id, XElement? definition)
    {
        var last = id[(id.LastIndexOf('/') + 1)..];
        if (SmartArtLib.Layout(last) is { } direct)
            return direct.Name;
        var lower = last.ToLowerInvariant();
        foreach (var (part, layout) in new[] { ("funnel", "funnel1"), ("hexagon", "AlternatingHexagons"), ("plusandminus", "PlusandMinus"), ("hlist6", "hList6"),
                     ("hierarchy4", "hierarchy4"), ("chevron2", "chevron2"), ("hprocess3", "hProcess3"), ("arrow2", "arrow2"), ("arrow5", "radial4"),
                     ("arrow1", "radial5"), ("radial4", "radial4"), ("radial5", "radial5"), ("cycle3", "cycle3"), ("cycle8", "cycle8"),
                     ("chart3", "chart3"), ("venn3", "venn3"), ("horizontalorganizationchart", "HorizontalOrganizationChart"),
                     ("horizontalmultilevelhierarchy", "HorizontalMultiLevelHierarchy"), ("chevron", "chevron1"), ("timeline", "hProcess10"),
                     ("stepup", "StepUpProcess"), ("bprocess", "bProcess3"), ("target", "target1"), ("gear", "gear1"), ("opposing", "arrow4"),
                     ("arrow4", "arrow4"), ("cycle", "cycle2"), ("radial", "radial1"), ("venn", "venn1"), ("pyramid3", "pyramid3"),
                     ("pyramid", "pyramid1"), ("orgchart", "orgChart1"), ("hierarchy2", "hierarchy2"), ("hierarchy", "hierarchy1"),
                     ("equation", "equation1"), ("matrix1", "matrix1"), ("matrix", "matrix2"), ("hlist", "hList1"), ("process2", "process2"),
                     ("process", "process1"), ("default", "default"), ("list", "vList2") })
        {
            if (lower.Contains(part, StringComparison.Ordinal))
                return layout;
        }
        var category = (string?)definition?.Descendants().FirstOrDefault(e => e.Name.LocalName == "cat")?.Attribute("type");
        return category switch
        {
            "process" => "process1",
            "cycle" => "cycle2",
            "relationship" => "venn1",
            "pyramid" => "pyramid1",
            "matrix" => "matrix2",
            "hierarchy" => "orgChart1",
            _ => "vList2",
        };
    }
}
