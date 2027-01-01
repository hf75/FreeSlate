using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pptx;

/// <summary>
/// Renders a:tbl (catalog: table.structure, table.cells, table.styles): the grid is laid out by the engine,
/// rows grow to fit their text, and every cell gets fill, borders and text from its own properties and from the
/// table style parts that apply to it.
/// </summary>
public sealed partial class TableRenderer(SlideContext slide, SvgPaint paint, TextRenderer text)
{
    const double PxPerPt = 96.0 / 72;

    /// <summary>Style parts in the order PowerPoint applies them; later parts win.</summary>
    static readonly string[] PartOrder = ["wholeTbl", "band1H", "band2H", "band1V", "band2V", "lastCol", "firstCol", "lastRow", "firstRow", "seCell", "swCell", "neCell", "nwCell"];

    sealed record Cell(XElement Element, int Row, int Column, int RowSpan, int ColumnSpan);

    /// <summary>
    /// The table drawn (in pixels, frame-local): its definitions, the shadow and glow its effects cast, the cells'
    /// fills, their borders and their text; and the table's size in pixels.
    /// </summary>
    public (List<SceneItem> Items, double Width, double Height) Render(XElement table)
    {
        var tblPr = table.Element(Ns.A + "tblPr");
        var columns = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Select(c => (c.Long("w") ?? 0) / Units.EmuPerPoint).ToList() ?? [];
        var rows = table.Elements(Ns.A + "tr").ToList();
        if (columns.Count == 0 || rows.Count == 0)
            return ([], 0, 0);

        var style = Style(tblPr);

        var cells = CellsOf(rows, columns.Count);
        var xs = Edges(columns);
        var (heights, layouts) = Heights(rows, columns, cells, style, tblPr);
        var ys = new double[rows.Count + 1];
        for (var r = 0; r < rows.Count; r++)
            ys[r + 1] = ys[r] + heights[r];

        var defs = new StringBuilder();
        var fills = new List<SceneItem>();
        var borders = new List<SceneItem>();
        // Beveled cells lie over the borders round them, diagonals over everything but the text (measured).
        var bevels = new List<SceneItem>();
        var diagonals = new List<Line>();
        var texts = new List<SceneItem>();
        var covers = new Cell?[rows.Count, columns.Count];
        var partsOf = new Dictionary<Cell, List<XElement>>();

        // The table background behind all cells: the table's own fill, else the style's tblBg (a fill or a
        // theme fill reference), visible through cells without a fill or with transparent ones.
        var background = TableBackground(tblPr, style);
        if (background is not NoFill)
            fills.Add(new ShapeRectItem(0, 0, xs[^1] * PxPerPt, ys[^1] * PxPerPt, background, null, paint.Fill(background, xs[^1] * PxPerPt, ys[^1] * PxPerPt, defs)) { AtOrigin = true });

        // A right-to-left table (tblPr rtl) puts its first column on the right: every cell is mirrored with its left
        // and right borders, the text in it is not (measured).
        var rtl = tblPr.Bool("rtl") == true;
        foreach (var cell in cells)
        {
            var parts = partsOf[cell] = PartsOf(cell, rows.Count, columns.Count, tblPr, style);
            for (var r = cell.Row; r < Math.Min(rows.Count, cell.Row + cell.RowSpan); r++)
            {
                for (var c = cell.Column; c < Math.Min(columns.Count, cell.Column + cell.ColumnSpan); c++)
                    covers[r, c] = cell;
            }
            var w = Span(xs, cell.Column, cell.ColumnSpan);
            var x = rtl ? xs[^1] - xs[cell.Column] - w : xs[cell.Column];
            var y = ys[cell.Row];
            var h = Math.Max(0, ys[Math.Min(rows.Count, cell.Row + cell.RowSpan)] - y);
            var tcPr = cell.Element.Element(Ns.A + "tcPr");

            var fill = CellFill(tcPr, parts);
            var cell3D = tcPr?.Element(Ns.A + "cell3D")
                         ?? Enumerable.Range(0, parts.Count).Reverse().Select(i => parts[i].Element(Ns.A + "tcStyle")?.Element(Ns.A + "cell3D")).FirstOrDefault(e => e != null);
            if (cell3D?.Element(Ns.A + "bevel") is { } bevel)
                bevels.Add(new MarkupItem(Beveled(cell3D, bevel, fill, x, y, w, h, defs)));
            else if (fill is GradientFill or PictureFill { Tiling: null } or PatternFill { Hatch: not null })
            {
                // What spans the cell begins at the cell's own corner; tiles lie from the table's (measured).
                fills.Add(new TransformItem(Matrix.Translate(x * PxPerPt, y * PxPerPt),
                    [new ShapeRectItem(0, 0, w * PxPerPt, h * PxPerPt, fill, null, paint.Fill(fill, w * PxPerPt, h * PxPerPt, defs))]));
            }
            else if (fill is not NoFill)
                fills.Add(new ShapeRectItem(x * PxPerPt, y * PxPerPt, w * PxPerPt, h * PxPerPt, fill, null, paint.Fill(fill, w * PxPerPt, h * PxPerPt, defs)));

            if ((Own(cell, "lnTlToBr") ?? Border(parts, _ => "tl2br").Outline) is { Visible: true } falling)
                diagonals.Add(new Line(falling, x, y, x + w, y + h, default));
            if ((Own(cell, "lnBlToTr") ?? Border(parts, _ => "tr2bl").Outline) is { Visible: true } rising)
                diagonals.Add(new Line(rising, x, y + h, x + w, y, default));

            var (marL, marR, marT, marB) = Margins(cell.Element);
            if (rtl)
                (marL, marR) = (marR, marL);
            var centered = tcPr.Bool("anchorCtr") == true;
            var mode = Turned(cell);
            if (centered && mode == null)
                TextLayout.CenterBlock(layouts[cell], w - marL - marR);
            if (text.Tagged != null)
                text.Tagged = cell.Element.Element(Ns.A + "txBody") ?? cell.Element;
            texts.AddRange(mode != null
                ? text.EmitTurned(layouts[cell], mode, x + marL, y + marT, w - marL - marR, h - marT - marB, tcPr.Str("anchor") ?? "t", centered)
                : text.Emit(layouts[cell], x + marL, y + marT, h - marT - marB, tcPr.Str("anchor") ?? "t"));
        }

        var lines = Lines(Borders(covers, cell => partsOf[cell]), xs, ys, rtl);
        foreach (var line in lines)
            Draw(borders, defs, line);
        borders.AddRange(bevels);
        foreach (var line in diagonals)
            Draw(borders, defs, line);
        // The table's effects (a:tblPr/a:effectLst): the cells' fills and borders cast its shadow and glow, the text
        // does not; translucent fills let the shadow show through (measured: LibreOffice's table-shadow-blur).
        List<SceneItem> cast = [.. fills, .. borders];
        var body = new List<SceneItem>(cast);
        var effects = tblPr?.Element(Ns.A + "effectLst");
        // The outer shadow is a moved copy of the table behind it, landing between pixels as an SVG offset does not in
        // the browser (whole pixels there); the borders cast it from their own lines, not from the pixels they are
        // drawn on (see Draw); scaled, skewed or flipped about its alignment point as for shapes (measured:
        // LibreOffice's tdf150020-shadow-alignment, a black shadow 130 % the table's size about its center).
        var widest = lines.Concat(diagonals).Select(l => Width(l.Outline)).DefaultIfEmpty(0).Max();
        var behind = new List<SceneItem>();
        foreach (var copy in SvgEffects.Shadows(effects, slide.Colors, xs[^1] * PxPerPt, ys[^1] * PxPerPt, defs, moved: true, reach: widest))
        {
            // Moved only, the lines' samples are taken where the shadow lands.
            var t = copy.Transform;
            (double X, double Y)? moved = Math.Abs(t.A - 1) < 1e-9 && Math.Abs(t.B) < 1e-9 && Math.Abs(t.C) < 1e-9 && Math.Abs(t.D - 1) < 1e-9 ? (t.E, t.F) : null;
            var shadows = new List<SceneItem>();
            foreach (var line in lines.Concat(diagonals))
                Draw(shadows, defs, line, shadow: true, moved: moved);
            behind.Add(new FilterItem(copy.Filter, copy.Model, [new TransformItem(copy.Transform, [.. fills, .. bevels, .. shadows])]));
        }
        if (behind.Count > 0)
        {
            effects = new XElement(effects!);
            effects.Elements().Where(e => e.Name.LocalName is "outerShdw" or "prstShdw").Remove();
        }
        if (SvgEffects.FilterOf(effects, slide.Colors, xs[^1] * PxPerPt, ys[^1] * PxPerPt, defs, parts: SvgEffects.Parts.Outer) is { } outer)
            body.Insert(0, new FilterItem(outer.Id, outer.Model, cast));
        body.InsertRange(0, behind);
        List<SceneItem> items = defs.Length > 0 ? [new DefsItem(defs.ToString())] : [];
        items.AddRange(body);
        items.AddRange(texts);
        return (items, xs[^1] * PxPerPt, ys[^1] * PxPerPt);
    }

    /// <summary>
    /// The cells with their spans, as PowerPoint finds them (measured with rows short of cells, spans without the cells they cover and
    /// covered cells without a span): a cell covers those of the file its spans reach, marked as covered (hMerge, vMerge) or not, but
    /// no place its row has no cell for; a marked cell no span reaches is a cell like others; and a row is filled up with empty cells.
    /// </summary>
    static List<Cell> CellsOf(List<XElement> rows, int columns)
    {
        var cells = new List<Cell>();
        var covered = new bool[rows.Count, columns];
        for (var r = 0; r < rows.Count; r++)
        {
            var own = rows[r].Elements(Ns.A + "tc").Take(columns).ToList();
            for (var c = 0; c < columns; c++)
            {
                if (covered[r, c])
                    continue;
                var tc = c < own.Count ? own[c] : new XElement(Ns.A + "tc", new XElement(Ns.A + "txBody", new XElement(Ns.A + "p")));
                var cell = new Cell(tc, r, c, Math.Clamp(tc.Int("rowSpan") ?? 1, 1, rows.Count - r), Math.Clamp(tc.Int("gridSpan") ?? 1, 1, Math.Max(1, own.Count - c)));
                cells.Add(cell);
                for (var down = r; down < r + cell.RowSpan; down++)
                {
                    for (var across = c; across < c + cell.ColumnSpan; across++)
                        covered[down, across] = true;
                }
            }
        }
        return cells;
    }

    /// <summary>Where the columns begin, and the last one ends.</summary>
    static double[] Edges(IReadOnlyList<double> columns)
    {
        var xs = new double[columns.Count + 1];
        for (var c = 0; c < columns.Count; c++)
            xs[c + 1] = xs[c] + columns[c];
        return xs;
    }

    /// <summary>
    /// The rows' heights and the cells' laid-out texts. The stored height is a minimum: a row grows to fit the text of its cells, the last
    /// one of the rows a cell spans to what the rows before it leave. Vertical text makes no row higher than its margins and 2 points, and
    /// wraps at the height the rows have in the end (all measured).
    /// </summary>
    (double[] Heights, Dictionary<Cell, LaidOutText> Layouts) Heights(List<XElement> rows, IReadOnlyList<double> columns, List<Cell> cells, XElement? style, XElement? tblPr)
    {
        var xs = Edges(columns);
        var heights = rows.Select(r => (r.Long("h") ?? 0) / Units.EmuPerPoint).ToArray();
        var layouts = new Dictionary<Cell, LaidOutText>();
        double Before(Cell cell, int end) => Enumerable.Range(cell.Row, end - cell.Row).Sum(r => heights[r]);
        LaidOutText Laid(Cell cell, double width, bool wraps = true) =>
            text.Along(Turned(cell), () => text.LayoutCell(cell.Element.Element(Ns.A + "txBody") ?? new XElement(Ns.A + "txBody"), TextStyles(style, Parts(cell, rows.Count, columns.Count, tblPr)), width, wraps));
        foreach (var cell in cells.OrderBy(c => c.Row + c.RowSpan))
        {
            var (marL, marR, marT, marB) = Margins(cell.Element);
            var extent = 2.0;
            if (Turned(cell) == null)
                extent = (layouts[cell] = Laid(cell, Span(xs, cell.Column, cell.ColumnSpan) - marL - marR)).Bound;
            var last = cell.Row + cell.RowSpan - 1;
            heights[last] = Math.Max(heights[last], extent + marT + marB - Before(cell, last));
        }
        foreach (var cell in cells.Where(c => Turned(c) != null))
        {
            var (_, _, marT, marB) = Margins(cell.Element);
            var stacked = Turned(cell) is "wordArtVert" or "wordArtVertRtl";
            layouts[cell] = Laid(cell, stacked ? 1e6 : Math.Max(1, Before(cell, cell.Row + cell.RowSpan) - marT - marB), !stacked);
        }
        return (heights, layouts);
    }

    /// <summary>The parts of the table's style that apply to a cell, lowest priority first.</summary>
    static List<XElement> PartsOf(Cell cell, int rowCount, int columnCount, XElement? tblPr, XElement? style) =>
        [.. Parts(cell, rowCount, columnCount, tblPr).Select(p => style?.Element(Ns.A + p)).Where(p => p != null).Cast<XElement>()];

    Fill TableBackground(XElement? tblPr, XElement? style)
    {
        if (tblPr?.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill" or "blipFill" or "noFill") is { } own)
            return FillReader.Read(own, slide.Colors);
        var tblBg = style?.Element(Ns.A + "tblBg");
        if (tblBg?.Element(Ns.A + "fillRef") is { } fillRef && slide.Theme.FillStyle(fillRef.Int("idx") ?? 0) is { } themed)
            return slide.ThemedFill(themed, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(fillRef)));
        if (tblBg?.Element(Ns.A + "fill")?.Elements().FirstOrDefault() is { } fill)
            return FillReader.Read(fill, slide.Colors);
        return Fill.None;
    }

    static double Span(double[] xs, int start, int count) => xs[Math.Min(xs.Length - 1, start + count)] - xs[start];

    static string Px(double points) => Units.Css(points * PxPerPt);

    static (double L, double R, double T, double B) Margins(XElement tc)
    {
        var tcPr = tc.Element(Ns.A + "tcPr");
        double M(string name, long fallback) => (tcPr.Long(name) ?? fallback) / Units.EmuPerPoint;
        return (M("marL", 91440), M("marR", 91440), M("marT", 45720), M("marB", 45720));
    }

    /// <summary>
    /// The table style: PowerPoint draws tables only in its built-in styles, looked up by a:tableStyleId (measured: a
    /// definition in ppt/tableStyles.xml never shows, nor does an inline a:tableStyle; a built-in id draws the built-in
    /// style whatever the file defines under it, and any other id draws No Style, Table Grid, as does a table without
    /// one, not the presentation's default style).
    /// </summary>
    static XElement? Style(XElement? tblPr) =>
        BuiltInTableStyles.Find(tblPr?.Element(Ns.A + "tableStyleId")?.Value ?? "") ?? BuiltInTableStyles.Find(BuiltInTableStyles.TableGrid);

    /// <summary>The names of the style parts that apply to a cell, lowest priority first.</summary>
    static List<string> Parts(Cell cell, int rowCount, int columnCount, XElement? tblPr)
    {
        bool Flag(string name) => tblPr.Bool(name) ?? false;
        var first = Flag("firstRow") && cell.Row == 0;
        var last = Flag("lastRow") && cell.Row + cell.RowSpan >= rowCount;
        var firstCol = Flag("firstCol") && cell.Column == 0;
        var lastCol = Flag("lastCol") && cell.Column + cell.ColumnSpan >= columnCount;
        var parts = new List<string> { "wholeTbl" };
        if (Flag("bandRow") && !first && !last)
            parts.Add((cell.Row - (Flag("firstRow") ? 1 : 0)) % 2 == 0 ? "band1H" : "band2H");
        if (Flag("bandCol") && !firstCol && !lastCol)
            parts.Add((cell.Column - (Flag("firstCol") ? 1 : 0)) % 2 == 0 ? "band1V" : "band2V");
        if (lastCol) parts.Add("lastCol");
        if (firstCol) parts.Add("firstCol");
        if (last) parts.Add("lastRow");
        if (first) parts.Add("firstRow");
        if (last && lastCol) parts.Add("seCell");
        if (last && firstCol) parts.Add("swCell");
        if (first && lastCol) parts.Add("neCell");
        if (first && firstCol) parts.Add("nwCell");
        return parts.OrderBy(p => Array.IndexOf(PartOrder, p)).ToList();
    }

    static List<XElement> TextStyles(XElement? style, List<string> parts) =>
        parts.AsEnumerable().Reverse()
            .Select(p => style?.Element(Ns.A + p)?.Element(Ns.A + "tcTxStyle"))
            .Where(t => t != null).Cast<XElement>().ToList();

    /// <summary>
    /// A beveled cell (a:cell3D, catalog: table.cells): the cell with its fill as a shape with a top bevel seen from the front, in the
    /// cell's light, by default the flood from the top. Its material does not matter (measured: twelve of them look alike, as
    /// warmMatte does), and a cell without a fill is a touch of black under the light.
    /// </summary>
    string Beveled(XElement cell3D, XElement bevel, Fill fill, double x, double y, double w, double h, StringBuilder defs)
    {
        var (pw, ph) = (w * PxPerPt, h * PxPerPt);
        var width = Math.Min(Units.ToPx(bevel.Long("w") ?? 76200), Math.Min(pw, ph) / 2);
        var height = Units.ToPx(bevel.Long("h") ?? 76200);
        if (width < 0.01 || height < 0.01)
            (width, height) = (0, 0);
        var scene = new XElement(Ns.A + "scene3d", new XElement(Ns.A + "camera", new XAttribute("prst", "orthographicFront")),
            cell3D.Element(Ns.A + "lightRig") is { } rig ? new XElement(rig) : new XElement(Ns.A + "lightRig", new XAttribute("rig", "flood"), new XAttribute("dir", "t")));
        var camera = Camera.Read(scene)!;
        var lighting = Lighting.For(scene, null);
        var solid = new Solid(camera, lighting, pw, ph, 0, false, false);
        var light = lighting.Shade((0, 0, 1), camera.View((0, 0, 0)));
        var color = fill switch { NoFill => new RgbColor(0, 0, 0, 20 / 255.0), SolidFill own => own.Color, _ => (RgbColor?)null };
        if (fill is GradientFill gradient)
            fill = gradient with { Lit = true };
        solid.Bevel([[(0, 0), (pw, 0), (pw, ph), (0, ph)]], width, height, BevelProfiles.Get(bevel.Attribute("prst")?.Value), color);
        string face;
        if (color is { } plain)
        {
            // The face inside the bevel; a translucent one ends a little before the lines that close the seams of the bevel's strips.
            var inset = width + (plain.A < 1 && width > 0 ? 0.25 : 0);
            var (fw, fh) = (Math.Max(0, pw - 2 * inset), Math.Max(0, ph - 2 * inset));
            var lit = new SolidFill(Lighting.Apply(plain, Lighting.Through(light, plain.A)));
            face = $"<rect x=\"{Units.Css(inset)}\" y=\"{Units.Css(inset)}\" width=\"{Units.Css(fw)}\" height=\"{Units.Css(fh)}\"{paint.Fill(lit, fw, fh, defs)}/>";
        }
        else
            face = $"<g filter=\"url(#{SlideRenderer.LitFilter(light, defs)})\"><rect width=\"{Units.Css(pw)}\" height=\"{Units.Css(ph)}\"{paint.Fill(fill, pw, ph, defs)}/></g>";
        return $"<g transform=\"translate({Px(x)} {Px(y)})\">{face}{solid.Markup()}{solid.OverlayMarkup()}</g>";
    }

    Fill CellFill(XElement? tcPr, List<XElement> parts)
    {
        if (FillReader.FindFill(tcPr) is { } own)
            return FillReader.Read(own, slide.Colors, slide.Images(slide.SlidePart), slide.ImageSizes(slide.SlidePart));
        for (var i = parts.Count - 1; i >= 0; i--)
        {
            var tcStyle = parts[i].Element(Ns.A + "tcStyle");
            if (tcStyle?.Element(Ns.A + "fill") is { } fill && FillReader.FindFill(fill) is { } styled)
                return FillReader.Read(styled, slide.Colors);
            if (tcStyle?.Element(Ns.A + "fillRef") is { } fillRef && slide.Theme.FillStyle(fillRef.Int("idx") ?? 0) is { } themed)
                return slide.ThemedFill(themed, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(fillRef)));
        }
        return Fill.None;
    }

    /// <summary>The vertical text mode of a cell (tcPr vert), or null for horizontal text.</summary>
    static string? Turned(Cell cell) => cell.Element.Element(Ns.A + "tcPr").Str("vert") switch
    {
        { } mode when mode is "vert" or "vert270" or "eaVert" or "mongolianVert" or "wordArtVert" or "wordArtVertRtl" => mode,
        _ => null,
    };

    /// <summary>
    /// The borders on the table's grid: those left of its places and right of the last ones, and those above them and below the last
    /// ones. Between two cells the one before the edge (left of it, or above) decides: its own border, one without a line too, else
    /// the style's, of both cells' parts that of the latest; what the cell after the edge gives itself counts only at the table's left
    /// and top edge and where it begins beside a merged cell that began before it; where both began before, the border goes on
    /// (measured: borders given by either cell, against styles and beside merged cells; a total row's double top border, which the row
    /// above does not paint over).
    /// </summary>
    (Outline?[,] Verticals, Outline?[,] Horizontals) Borders(Cell?[,] covers, Func<Cell, List<XElement>> parts)
    {
        var (rows, columns) = (covers.GetLength(0), covers.GetLength(1));
        var (verticals, horizontals) = (new Outline?[rows, columns + 1], new Outline?[rows + 1, columns]);
        for (var r = 0; r <= rows; r++)
        {
            for (var c = 0; c <= columns; c++)
            {
                var here = r < rows && c < columns ? covers[r, c] : null;
                if (r < rows)
                {
                    var left = c > 0 ? covers[r, c - 1] : null;
                    verticals[r, c] = left == here ? null : left?.Row < r && here?.Row < r ? verticals[r - 1, c]
                        : Between(left, here, left?.Row < r, c == 0 || c == columns, "lnR", "lnL", "right", "left");
                }
                if (c < columns)
                {
                    var above = r > 0 ? covers[r - 1, c] : null;
                    horizontals[r, c] = above == here ? null : above?.Column < c && here?.Column < c ? horizontals[r, c - 1]
                        : Between(above, here, above?.Column < c, r == 0 || r == rows, "lnB", "lnT", "bottom", "top");
                }
            }
        }
        return (verticals, horizontals);

        Outline? Between(Cell? before, Cell? after, bool began, bool outside, string own, string next, string end, string start)
        {
            if ((before != null && (after == null || !began) ? Own(before, own) : Own(after, next)) is { } given)
                return given;
            // A style part's borders refer to its own region (a row, a column, a corner cell or the whole table): an edge on the
            // region's outline takes top/bottom/left/right, an edge inside it insideH/insideV.
            string Side(string part, string outer) => outside || part.EndsWith("Cell", StringComparison.Ordinal) ||
                (outer is "top" or "bottom" ? part is "band1H" or "band2H" or "firstRow" or "lastRow" : part is "band1V" or "band2V" or "firstCol" or "lastCol")
                    ? outer : outer is "top" or "bottom" ? "insideH" : "insideV";
            var first = before == null ? (null, -1) : Border(parts(before), part => Side(part, end));
            var second = after == null ? (null, -1) : Border(parts(after), part => Side(part, start));
            return second.Priority >= first.Priority ? second.Outline : first.Outline;
        }
    }

    /// <summary>A border the cell's own properties give, also one without a line, or null.</summary>
    Outline? Own(Cell? cell, string side) =>
        cell?.Element.Element(Ns.A + "tcPr")?.Element(Ns.A + side) is { } line ? OutlineReader.Merge([(line, slide.Colors)]) : null;

    /// <summary>The border the style's parts give a side of a cell, that of the latest of them, with its priority.</summary>
    (Outline? Outline, int Priority) Border(List<XElement> parts, Func<string, string> side)
    {
        for (var i = parts.Count - 1; i >= 0; i--)
        {
            var border = parts[i].Element(Ns.A + "tcStyle")?.Element(Ns.A + "tcBdr")?.Element(Ns.A + side(parts[i].Name.LocalName));
            var priority = Array.IndexOf(PartOrder, parts[i].Name.LocalName);
            if (border?.Element(Ns.A + "ln") is { } line)
                return (OutlineReader.Merge([(line, slide.Colors)]), priority);
            if (border?.Element(Ns.A + "lnRef") is { } lnRef && slide.Theme.LineStyle(lnRef.Int("idx") ?? 0) is { } themed)
                return (OutlineReader.Merge([(themed, slide.Colors.WithPlaceholder(slide.Colors.ResolveChild(lnRef)))]), priority);
        }
        return (null, -1);
    }

    /// <summary>
    /// A border, or with <paramref name="shadow"/> the line it casts the table's shadow with, moved by
    /// <paramref name="moved"/> where the shadow only moves the table. PowerPoint draws a solid border thinner
    /// than 1.5 px one pixel wide (DrawnWidth), a dashed one in its own width (at least a pixel: thinner ones are not
    /// measured), its pattern repeating in that exact width rather than in whole pixels as shape outlines do and
    /// starting where the line starts, left to right and top to bottom whichever side of the cell it lies on (measured:
    /// LibreOffice's sd/tableBorderLineStyle, nine one-cell tables with 1 pt borders in every preset, 37 179 pixels
    /// about them within a level of that, the lines blending one over another at the corners; sd/tdt142291, 1.5 pt
    /// borders whose bottom dashes run on across two cells). The shadow takes every border's own line so (its own width
    /// and reach, the dashes so), not the pixels the border is drawn on (measured: LibreOffice's oox/table-shadow, 1 pt
    /// borders drawn 1 px wide whose red shadow, 9.43 px off, is 1.33 px wide and reaches beyond the corners; the pixels
    /// about it within a level of that, but for a row whose sample lies 0.0003 px off the bottom line's edge).
    /// </summary>
    void Draw(List<SceneItem> items, StringBuilder defs, Line line, bool shadow = false, (double X, double Y)? moved = null)
    {
        var outline = line.Outline;
        var flat = outline with { Cap = "flat" };
        var (px1, py1, px2, py2) = (line.X1 * PxPerPt, line.Y1 * PxPerPt, line.X2 * PxPerPt, line.Y2 * PxPerPt);
        var exact = Units.ToPx(outline.WidthEmu);
        var dashed = Dashed(outline);
        if (py1 == py2)
            (px1, px2) = (px1 - line.Reach.Start, px2 + line.Reach.End);
        else if (px1 == px2)
            (py1, py2) = (py1 - line.Reach.Start, py2 + line.Reach.End);
        if (CompoundLines.Parts(outline.Compound) != null)
        {
            // Double, thick-thin and triple borders (catalog: line.compound) as parallel strokes.
            var path = new Drawing.Geometry.EvaluatedPath(
                [new Drawing.Geometry.PathSegment('M', [px1, py1]), new Drawing.Geometry.PathSegment('L', [px2, py2])], "none", true);
            items.AddRange(CompoundLines.Strokes(path, flat, part => paint.Stroke(part, 0, 0, defs)));
            return;
        }
        if (dashed)
            flat = ExactDashes(flat);
        var width = shadow ? exact : dashed ? Math.Max(1, exact) : DrawnWidth(outline);
        // A border of a table that is only moved covers the pixels as PowerPoint's samples see it (Sampled): its band
        // across it and its ends along it; a shadow's line where the shadow lands.
        if (text.Grid is { } grid && (px1 == px2 || py1 == py2) && (!shadow || moved != null))
        {
            var device = slide.Presentation.Pixels.OfTables;
            var (ox, oy) = (grid.X + (moved?.X ?? 0), grid.Y + (moved?.Y ?? 0));
            double End(double v, double origin, bool down) => Sampled(origin + v, 0, down, down ? device.Y : device.X).At - origin;
            if (py1 == py2)
            {
                (var at, width) = Sampled(oy + py1, width, down: true, device.Y);
                (py1, py2, px1, px2) = (at - oy, at - oy, End(px1, ox, false), End(px2, ox, false));
            }
            else
            {
                (var at, width) = Sampled(ox + px1, width, down: false, device.X);
                (px1, px2, py1, py2) = (at - ox, at - ox, End(py1, oy, true), End(py2, oy, true));
            }
        }
        items.Add(new ShapePathItem($"M{Units.Css(px1)} {Units.Css(py1)}L{Units.Css(px2)} {Units.Css(py2)}", Fill.None, flat,
            $" fill=\"none\"{paint.Stroke(flat, 0, 0, defs, drawnWidth: width)}"));
    }

    /// <summary>A dashed border of a single line (compound ones keep their dashes as before, not measured).</summary>
    static bool Dashed(Outline? outline) => Dashes.IsDashed(outline) && CompoundLines.Parts(outline!.Compound) == null;

    /// <summary>
    /// The outline with its dash pattern in its exact width as table borders repeat it (see Draw), where slides repeat
    /// patterns in whole pixels (SvgPaint.DashUnit): a custom pattern scaled by the width over that unit, which the
    /// browser and Skia then draw alike.
    /// </summary>
    Outline ExactDashes(Outline outline) =>
        Dashes.Pattern(outline) is { Length: > 0 } pattern && paint.DashUnit(outline) is var unit && unit > 0
            ? outline with { Dash = "custom", CustomDash = [.. pattern.Select(d => d * Units.ToPx(outline.WidthEmu) / unit)] }
            : outline;

    /// <summary>A line of the table (points) and how far (pixels) it reaches beyond its start and end, less than nothing where it stops short.</summary>
    readonly record struct Line(Outline Outline, double X1, double Y1, double X2, double Y2, (double Start, double End) Reach);

    /// <summary>
    /// The lines on the table's grid in the order they are drawn: between the columns, between the rows, the table's sides, its top and
    /// bottom. Edges in a row with the same border are one line, a dashed one's pattern runs on across the cells. Where a line ends, half
    /// the widest border across it there lies on either side: the line reaches over it, unless a border as wide follows, which it meets in
    /// the middle, or a wider one, before which it stops (measured with thick borders in several colors). A dashed one stops at the near
    /// side of what lies across it inside the table, and reaches half its own width over the table's corners (measured:
    /// tests/corpus/pptx/generated/tables slide 4, a cell's 2 pt dashed bottom between 1 pt borders: its dashes start 0.67 px after the
    /// left one, 2 px later than half its width before it; sd/tableBorderLineStyle and sd/tdt142291 at the corners).
    /// </summary>
    static List<Line> Lines((Outline?[,] Verticals, Outline?[,] Horizontals) borders, double[] xs, double[] ys, bool rtl)
    {
        var lines = new List<Line>();
        var (rows, columns) = (ys.Length - 1, xs.Length - 1);
        for (var c = 1; c < columns; c++)
            Along(true, c);
        for (var r = 1; r < rows; r++)
            Along(false, r);
        Along(true, 0);
        Along(true, columns);
        Along(false, 0);
        Along(false, rows);
        return lines;

        void Along(bool vertical, int line)
        {
            var (count, sides) = vertical ? (rows, columns) : (columns, rows);
            Outline? At(int i) => i < 0 || i >= count ? null : vertical ? borders.Verticals[i, line] : borders.Horizontals[line, i];
            Outline? Crossing(int point, int side) => side < 0 || side >= sides ? null : vertical ? borders.Horizontals[point, side] : borders.Verticals[side, point];
            for (int first = 0, end; first < count; first = end)
            {
                end = first + 1;
                if (At(first) is not { Visible: true } outline)
                    continue;
                while (end < count && At(end) is { Visible: true } next && Same(outline, next))
                    end++;
                double Reach(int point, Outline? beyond)
                {
                    var (own, other, across) = (Width(outline), Width(beyond), Math.Max(Width(Crossing(point, line - 1)), Width(Crossing(point, line))));
                    return Dashed(outline) ? (point == 0 || point == count ? own : -across) / 2 : other < own ? across / 2 : other > own ? -across / 2 : 0;
                }
                var (from, to, reach) = vertical ? (ys[first], ys[end], (Reach(first, At(first - 1)), Reach(end, At(end))))
                    : rtl ? (xs[^1] - xs[end], xs[^1] - xs[first], (Reach(end, At(end)), Reach(first, At(first - 1))))
                    : (xs[first], xs[end], (Reach(first, At(first - 1)), Reach(end, At(end))));
                if (to - from < 1e-6)
                    continue;
                var at = !vertical ? ys[line] : rtl ? xs[^1] - xs[line] : xs[line];
                lines.Add(vertical ? new Line(outline, at, from, at, to, reach) : new Line(outline, from, at, to, at, reach));
            }
        }

        static bool Same(Outline a, Outline b) =>
            a == b || a with { CustomDash = null } == b with { CustomDash = null } && (a.CustomDash ?? []).SequenceEqual(b.CustomDash ?? []);
    }

    /// <summary>The width of a border in pixels, nothing where there is none.</summary>
    static double Width(Outline? outline) => outline is { Visible: true } ? Units.ToPx(outline.WidthEmu) : 0;

    /// <summary>
    /// The width PowerPoint draws a cell border with: at least a pixel, and below 1.5 px exactly one, where it is
    /// antialiased on its own place, not snapped to the pixels as shape outlines are (measured with local/lw-probe at
    /// 96 dpi: borders of 0.25 to 1 pt are 1 px wide, of 1.25 pt 1.67 px, of 1.5 pt and more their own width).
    /// </summary>
    static double DrawnWidth(Outline outline) => Units.ToPx(outline.WidthEmu) is var width && width < 1.5 ? 1 : width;

    /// <summary>
    /// A band of <paramref name="width"/> pixels about <paramref name="at"/> (slide pixels) as PowerPoint's antialiasing
    /// covers it: it samples a pixel at a quarter's top down a column (k/4) and at an eighth's left along a row (k/8),
    /// so the band covers what lies between its edges moved on to the next quarter or eighth, which the browser then
    /// covers exactly (measured with local/lw-probe and LibreOffice's table decks: a 1 px border 0.06 px below a pixel's
    /// top covers 3/4 of that row and 1/4 of the next; one 0.17 px right of a pixel's left 6/8 of it and 2/8 of the next).
    /// The samples lie on the device's pixels, <paramref name="scale"/> of them a slide pixel along the band's axis.
    /// </summary>
    static (double At, double Width) Sampled(double at, double width, bool down, double scale)
    {
        double Snap(double v) => (down ? Math.Ceiling(v * scale * 4 - 1e-9) / 4 : Math.Ceiling(v * scale * 8 - 1e-9) / 8) / scale;
        var (from, to) = (Snap(at - width / 2), Snap(at + width / 2));
        return ((from + to) / 2, to - from);
    }
}
