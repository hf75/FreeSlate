using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A sheet's drawing (ECMA-376 Part 1, 20.5): its pictures, shapes, text boxes, groups, connectors and charts, drawn by
/// the slide renderer as the PresentationML shapes they are written like, each where its anchor puts it on the page.
/// A hidden object is left out, on paper also one that does not print with the sheet (fPrintsWithSheet), as Excel leaves
/// them out of what prints (tests/corpus/xlsx/print/d-extent).
/// </summary>
sealed partial class SheetDrawings
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    /// <summary>English Metric Units in a pixel at 96 to the inch, and in a point.</summary>
    const double EmuPerPixel = 9525, EmuPerPoint = 12700;

    /// <summary>
    /// An anchored object, the one at Index among those of the sheet (Worksheet.Drawings): the cell its first corner lies in with the offset into it (EMU), and the cell its last corner
    /// lies in with the offset into that. A sized object (one anchored by one cell or by its position) keeps its size,
    /// Width by Height in EMU, wherever its cells print; its last cell is where that size ends on the screen.
    /// </summary>
    public sealed record Anchor(int Column, long ColumnOffset, int Row, long RowOffset, int ToColumn, long ToColumnOffset, int ToRow, long ToRowOffset,
        bool Sized, long Width, long Height, XElement Shape, int Index = 0)
    {
        /// <summary>The form control, ActiveX control or embedded object it is, which other parts of the sheet have too; null for others.</summary>
        public KeptObject? Kept { get; init; }

        /// <summary>The part whose relationships the shape names, where that is not the drawing.</summary>
        public string? Source { get; init; }

        /// <summary>The ground and the line around the picture of an embedded object; null for others.</summary>
        public ObjectLook? Look { get; init; }

        /// <summary>
        /// Which of what a group holds it draws, by the order that lies in, where controls or embedded objects lie among it,
        /// which are drawn on their own; null for a whole group and for any other object.
        /// </summary>
        public (int First, int End)? Among { get; init; }

        /// <summary>How many objects of its group lie beneath it.</summary>
        public int Layer => Among?.First ?? Kept?.Leaf ?? 0;

        /// <summary>Of an object that goes with no cell how far it stands from the sheet's first corner, in EMU; null for any other.</summary>
        public (long X, long Y)? At { get; init; }

        /// <summary>Of a control or an embedded object in a group the place of the group: on a sheet from right to left that is turned, not what lies in it.</summary>
        public Anchor? Group { get; init; }

        /// <summary>The cells a picture of cells shows; null for any other object.</summary>
        public string? Cells { get; init; } = LivePictures.Reference(Shape);

        /// <summary>How far the object is turned, in degrees.</summary>
        public double Turn => turn ??= Shape.Name.LocalName == "graphicFrame" ? 0 : ObjectFrame.Of(Shape).Turn;

        double? turn;

        /// <summary>What the object covers as it is turned, of one that stands in such a box: a corner may reach beyond that.</summary>
        public (double Left, double Top, double Right, double Bottom) Covers(double left, double top, double right, double bottom) =>
            Turn == 0 ? (left, top, right, bottom) : ObjectFrame.In((left, top, right - left, bottom - top), Turn, false, false).Covers;

        /// <summary>
        /// How far beyond its box the line around a shape or picture and its shadow are seen, in hundredths of a millimeter, as LibreOffice counts them for the pages an object
        /// takes: half as far as the line is wide, one at least (measured with its version 26.8, eleven looks to a hundredth).
        /// </summary>
        public (double Left, double Top, double Right, double Bottom) Beyond
        {
            get
            {
                if (Kept != null || Shape.Name.LocalName is not ("sp" or "pic" or "cxnSp") || Shape.Element(Xdr + "spPr") is not { } look)
                    return default;
                var line = look.Element(Ns.A + "ln") is { } ln && ln.Element(Ns.A + "noFill") == null ? Math.Max(1, Math.Ceiling(Math.Round((ln.Long("w") ?? 0) / 360.0) / 2)) : 0;
                var (x, y) = look.Element(Ns.A + "effectLst")?.Element(Ns.A + "outerShdw") is { } shadow && (shadow.Long("dist") ?? 0) / 360.0 is var far
                    && Math.SinCos((shadow.Long("dir") ?? 0) / 60000.0 * Math.PI / 180) is var (sin, cos) ? (Math.Round(far * cos), Math.Round(far * sin)) : (0, 0);
                return (line + Math.Max(0, -x), line + Math.Max(0, -y), line + Math.Max(0, x), line + Math.Max(0, y));
            }
        }

        /// <summary>Whether the object shows cells, or a member of the group it is.</summary>
        public bool Live => live ??= Cells != null || Shape.Name.LocalName == "grpSp" && Shape.Descendants(LivePictures.A14 + "cameraTool").Any();

        bool? live;
    }

    readonly Workbook book;
    readonly Worksheet sheet;
    readonly string part;
    (SvgPaint Paint, SlideRenderer Renderer)? renderer;
    PresentationContext? presentation;
    SlideContext? context;

    /// <summary>The chart parts given the values of their cells for the renderer's context (see ChartValues).</summary>
    readonly HashSet<string> live = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What keeps the pictures the drawn objects name (see Rendering.Pictures), for the scenes that show them, those in pictures of cells with them.</summary>
    public object? Pictures => Anchors.Exists(a => a.Live) ? new[] { Taken, within } : Taken;

    object? Taken => presentation != null ? Rendering.Pictures.Taken(presentation) : null;

    readonly List<object> within = [];
    LiveNesting? nesting;

    /// <summary>Whether the objects are drawn for paper, and whether for a window itself rather than for a picture in it.</summary>
    bool paper, window;

    /// <summary>Whether the objects are drawn as they print in black and white.</summary>
    bool black;

    /// <summary>The slicers and timelines among the objects; null where there are none.</summary>
    public Slicers.SlicerPanels? Panels { get; private init; }

    /// <summary>The anchored objects in the order they are drawn, the later over the earlier.</summary>
    public List<Anchor> Anchors { get; } = [];

    /// <summary>
    /// On paper, in a file of another program, the objects nobody sees: LibreOffice prints all the pages there would be if they were
    /// seen, also those with nothing else (measured with 26.8: hidden themselves, with their row and with their column).
    /// </summary>
    public List<Anchor> Unseen { get; } = [];

    SheetDrawings(Worksheet sheet, string part)
    {
        book = sheet.Workbook;
        this.sheet = sheet;
        this.part = part;
    }

    /// <summary>What draws shapes made for a sheet, whose pictures are those another part of the workbook names.</summary>
    public static SheetDrawings Of(Worksheet sheet, string part, bool black = false) => new(sheet, part) { black = black };

    /// <summary>A rectangle, or a shape of another outline, with a fill and a line (a:ln) for <see cref="Render"/>.</summary>
    public static XElement Rectangle(XElement fill, XElement line, XElement? geometry = null) => new(Xdr + "sp",
        new XElement(Xdr + "nvSpPr", new XElement(Xdr + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(Xdr + "cNvSpPr")),
        new XElement(Xdr + "spPr", geometry ?? new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")), fill, line));

    /// <summary>A line from point to point of its box, in EMU, or the area it goes round, for <see cref="Render"/>.</summary>
    public static XElement Way(IReadOnlyCollection<(long X, long Y)> points, XElement? line, XElement? fill = null)
    {
        XElement Point((long X, long Y) at) => new(Ns.A + "pt", new XAttribute("x", at.X), new XAttribute("y", at.Y));
        return Rectangle(fill != null ? new XElement(fill) : new XElement(Ns.A + "noFill"), line != null ? new XElement(line) : new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")),
            new XElement(Ns.A + "custGeom", new XElement(Ns.A + "avLst"), new XElement(Ns.A + "pathLst",
                new XElement(Ns.A + "path", new XAttribute("w", Math.Max(1, points.Max(p => p.X))), new XAttribute("h", Math.Max(1, points.Max(p => p.Y))), fill == null ? new XAttribute("fill", "none") : null,
                    points.Select((p, i) => new XElement(Ns.A + (i == 0 ? "moveTo" : "lnTo"), Point(p))), fill != null ? new XElement(Ns.A + "close") : null))));
    }

    /// <summary>How high a box of that size has to be for the text in it, in points; null for one that does not grow with its text.</summary>
    public double? Needed(XElement box, double width, double height)
    {
        const uint Asked = 1;
        var shape = AsSlide(box, 0, 0, width, height);
        shape.Descendants(Ns.P + "cNvPr").First().SetAttributeValue("id", Asked);
        Renderer(new SvgPaint());
        var asks = new SlideRenderer(context!, new SvgPaint()) { Refitting = new HashSet<uint> { Asked } };
        asks.RenderItems(shape, part);
        return asks.Fitted.GetValueOrDefault(Asked)?.Height;
    }

    /// <summary>A sheet's drawing, or null for a sheet without one or without an object that prints.</summary>
    public static SheetDrawings? Read(SheetDevice device)
    {
        var sheet = device.Sheet;
        var package = sheet.Workbook.Package;
        if (sheet.Part is not { } sheetPart)
            return null;
        var kept = sheet.Objects.All;
        XDocument? document = null;
        var part = "";
        if (package.FirstRelationship(sheetPart, "drawing") is { External: false } relationship && package.Exists(relationship.Target))
        {
            try
            {
                document = package.ReadXml(relationship.Target);
                part = relationship.Target;
            }
            catch (System.Xml.XmlException)
            {
            }
        }
        if (document == null && kept.Count == 0)
            return null;
        // What an alternative of a slicer says goes when the shape is taken that stands for it.
        var panels = document != null ? Slicers.SlicerPanels.Read(sheet, document) : null;
        var drawings = new SheetDrawings(sheet, part) { Panels = panels, nesting = device.Nesting, paper = device.OnPaper, window = !device.OnPaper && device.Nesting == null, black = device.BlackAndWhite };
        if (kept.Count > 0)
            drawings.Read(kept, device);
        if (document?.Root is not { } root)
            return drawings.Anchors.Count + drawings.Unseen.Count > 0 ? drawings : null;
        DrawingAnchors.Number(root);
        DrawingAnchors.Settle(root);
        DrawingInk.Settle(sheet.Workbook, part, root);
        MarkupCompatibility.Process(document, chartEx: true);
        foreach (var anchor in root.Elements())
        {
            // The shapes that stand for controls and embedded objects have been read with those.
            if (kept.Count > 0 && SheetObjects.Stands(anchor) is > 0 and var id && sheet.Objects.Find(id) != null)
                continue;
            var index = DrawingAnchors.NumberOf(anchor);
            var shape = anchor.Elements().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp" or "contentPart");
            var unseen = shape?.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("hidden")?.Value is "1" or "true";
            if (shape == null || device.OnPaper && anchor.Element(Xdr + "clientData")?.Attribute("fPrintsWithSheet")?.Value is "0" or "false" || unseen && !drawings.Counts)
                continue;
            var from = anchor.Element(Xdr + "from");
            var to = anchor.Element(Xdr + "to");
            var ext = anchor.Element(Xdr + "ext");
            var had = drawings.Anchors.Count;
            switch (anchor.Name.LocalName)
            {
                case "twoCellAnchor" when from != null && to != null:
                    drawings.Anchors.Add(new Anchor(Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Number(to, "col", Grid.Columns), Offset(to, "colOff"), Number(to, "row", Grid.Rows), Offset(to, "rowOff"), false, 0, 0, shape));
                    if ((string?)anchor.Attribute("editAs") is { } goes && goes is "absolute" or "oneCell")
                        drawings.Anchors[^1] = drawings.Apart(drawings.Anchors[^1], withCell: goes == "oneCell");
                    break;
                case "oneCellAnchor" when from != null && ext != null:
                    drawings.Anchors.Add(Sized(device, Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null && !sheet.HasCells:
                    // A chart sheet's chart: its position counts from the corner of the page's margins (see PagePainter.ChartSheet).
                    drawings.Anchors.Add(new Anchor(0, Long(pos, "x"), 0, Long(pos, "y"), 0, 0, 0, 0, true, Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null:
                    var (column, columnOffset) = Cell(Long(pos, "x"), Grid.Columns, device.ScreenWidth);
                    var (row, rowOffset) = Cell(Long(pos, "y"), Grid.Rows, device.ScreenHeight);
                    drawings.Anchors.Add(Sized(device, column, columnOffset, row, rowOffset, Long(ext, "cx"), Long(ext, "cy"), shape) with { At = (Long(pos, "x"), Long(pos, "y")) });
                    break;
            }
            if (drawings.Anchors.Count == had)
                continue;
            var placed = drawings.Anchors[^1] with { Index = index };
            drawings.Anchors.RemoveAt(had);
            if (unseen)
            {
                drawings.Unseen.Add(placed);
                continue;
            }
            drawings.Anchors.AddRange(kept.Count > 0 && shape.Name.LocalName == "grpSp" ? drawings.Layers(placed) : [placed]);
        }
        if (kept.Count > 0)
            drawings.Anchors.Sort((a, b) => (a.Index, a.Layer).CompareTo((b.Index, b.Layer)));
        return drawings.Anchors.Count + drawings.Unseen.Count > 0 ? drawings : null;
    }

    /// <summary>Whether what nobody sees takes its place on the pages.</summary>
    bool Counts => paper && book.Said != null;

    DrawingEdits.Geometry? geometry;

    /// <summary>
    /// An object that goes with no cell: in a file of another program it stands on paper as far from the sheet's corner as the file
    /// says, however high the rows print. One that goes with its first cell alone is as large as the file says (measured with
    /// LibreOffice 26.8).
    /// </summary>
    Anchor Apart(Anchor anchor, bool withCell = false)
    {
        if (!paper || book.Said == null)
            return anchor;
        geometry ??= DrawingEdits.Geometry.Of(sheet);
        var (x, y) = geometry.Place((anchor.Column, anchor.ColumnOffset, anchor.Row, anchor.RowOffset));
        var (right, bottom) = geometry.Place((anchor.ToColumn, anchor.ToColumnOffset, anchor.ToRow, anchor.ToRowOffset));
        return anchor with { At = withCell ? null : (x, y), Sized = withCell, Width = right - x, Height = bottom - y };
    }

    /// <summary>
    /// Takes a group apart where controls and embedded objects lie in it, which are drawn on their own: what lies beneath
    /// the first of them is one part, what lies over that and beneath the next another, so that all lie as in the group.
    /// </summary>
    IEnumerable<Anchor> Layers(Anchor group)
    {
        // No group a hand has made changes between shapes and controls more often than this.
        const int Most = 500;
        var held = SheetDrawing.Leaves(group.Shape).ToList();
        var own = Enumerable.Range(0, held.Count).Where(i => SheetObjects.StandsFor(held[i]) is > 0 and var id && sheet.Objects.Find(id)?.Grouped != null).ToList();
        if (own.Count == 0)
            return [group];
        var (parts, first) = (new List<Anchor>(), 0);
        foreach (var end in own.Append(held.Count))
        {
            if (end > first)
            {
                var last = parts.Count == Most ? held.Count : end;
                var copy = new XElement(group.Shape);
                foreach (var (leaf, shape) in SheetDrawing.Leaves(copy).ToList().Index())
                {
                    if (leaf < first || leaf >= last)
                        shape.Remove();
                }
                parts.Add(group with { Shape = copy, Among = (first, last) });
                if (last > end)
                    break;
            }
            first = end + 1;
        }
        return parts;
    }

    /// <summary>The controls and embedded objects of the sheet, each at its number among the sheet's objects.</summary>
    void Read(IReadOnlyList<KeptObject> kept, SheetDevice device)
    {
        var drawn = sheet.DrawingPart is { } drawing && book.Parts.Find(drawing)?.Root is { } root ? DrawingAnchors.Of(root).ToList() : [];
        var undrawn = sheet.Objects.Undrawn.Select(k => k.Id).ToList();
        foreach (var one in kept)
        {
            if (one.Hidden && !Counts || device.OnPaper && !one.Prints || one.Corners() is not var (from, to, goes) || one.Picture(out var source) is var picture && picture == null && one.Kind != KeptKind.Control)
                continue;
            // A line for a signature shows who signed it, whatever picture the file has.
            picture = book.Signed(one) ?? picture;
            var placed = new Anchor(from.Column, from.ColumnOffset, from.Row, from.RowOffset, to.Column, to.ColumnOffset, to.Row, to.RowOffset, false, 0, 0, picture ?? one.Anchor,
                (one.Drawn ?? one.Group) is { } at ? drawn.IndexOf(at) : drawn.Count + undrawn.IndexOf(one.Id));
            // A picture of the VML alone, a line to sign on, keeps its size on paper, where an embedded object goes with its
            // cells (measured: 191.6 points of 192 beside columns that print by 7 percent wider).
            if (device.OnPaper && one.Kind == KeptKind.Picture)
                placed = placed with { Sized = true, Width = Along(from.Column, from.ColumnOffset, to.Column, to.ColumnOffset, device.ScreenWidth), Height = Along(from.Row, from.RowOffset, to.Row, to.RowOffset, device.ScreenHeight) };
            if (goes != DrawingPlacement.MoveAndSize)
                placed = Apart(placed, withCell: goes == DrawingPlacement.Move);
            (one.Hidden ? Unseen : Anchors).Add(placed with
            {
                Kept = one,
                Group = one is { Drawn: null, Group: { } group } && DrawingEdits.Marker(group, "from") is { } first && DrawingEdits.Marker(group, "to") is { } last
                    ? new Anchor(first.Column, first.ColumnOffset, first.Row, first.RowOffset, last.Column, last.ColumnOffset, last.Row, last.RowOffset, false, 0, 0, group) : null,
                Source = source,
                Look = ObjectLook.Of(one),
                // Files of before 2010 have a picture of cells in the VML alone.
                Cells = one.Kind == KeptKind.Picture && one.Shape?.Field("FmlaPict")?.TrimStart('=') is { Length: > 0 } cells ? cells : null,
            });
        }
    }

    /// <summary>How far it is from a place in one column or row to one in another on the screen, in EMU.</summary>
    static long Along(int first, long offset, int last, long lastOffset, Func<int, double> pixels)
    {
        var sum = Math.Min(lastOffset, pixels(last) * EmuPerPixel) - Math.Min(offset, pixels(first) * EmuPerPixel);
        for (var i = first; i < last; i++)
            sum += pixels(i) * EmuPerPixel;
        return (long)Math.Max(0, sum);
    }

    /// <summary>A sized object's anchor, its last cell where its size ends from its first corner on the screen.</summary>
    static Anchor Sized(SheetDevice device, int column, long columnOffset, int row, long rowOffset, long width, long height, XElement shape)
    {
        var (toColumn, toColumnOffset) = Cell(columnOffset + width, Grid.Columns, device.ScreenWidth, column);
        var (toRow, toRowOffset) = Cell(rowOffset + height, Grid.Rows, device.ScreenHeight, row);
        return new Anchor(column, columnOffset, row, rowOffset, toColumn, toColumnOffset, toRow, toRowOffset, true, width, height, shape);
    }

    /// <summary>
    /// The cell a distance in EMU from the start of a first cell reaches on the screen and the offset into it: a corner on
    /// the edge between two cells lies in the second.
    /// </summary>
    static (int Cell, long Offset) Cell(long emu, int count, Func<int, double> pixels, int first = 0)
    {
        var cell = first;
        var left = Math.Max(0, emu);
        while (cell < count - 1)
        {
            var size = (long)Math.Round(pixels(cell) * EmuPerPixel);
            if (left < size)
                break;
            left -= size;
            cell++;
        }
        return (cell, left);
    }

    static int Number(XElement marker, string name, int count) => (int)Math.Clamp(Long(marker.Element(Xdr + name)?.Value), 0, count - 1);

    static long Offset(XElement marker, string name) => Math.Max(0, Long(marker.Element(Xdr + name)?.Value));

    static long Long(XElement element, string attribute) => Long(element.Attribute(attribute)?.Value);

    static long Long(string? text) => long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    /// <summary>
    /// The items of an anchored object placed at a rectangle of the page in points: the shape written as PresentationML
    /// (the spreadsheet drawing's elements are those of a slide's shape tree), its transform set to the rectangle.
    /// </summary>
    public List<SceneItem> Render(Anchor anchor, SvgPaint paint, double x, double y, double width, double height)
    {
        // An object that lies across stands in a box as wide as it is high: that is what its anchor has (measured).
        var own = anchor.Shape.Name.LocalName == "graphicFrame" ? default : ObjectFrame.Of(anchor.Shape);
        var frame = ObjectFrame.In((x, y, width, height), own.Turn, own.Across, own.Down);
        if (anchor.Cells is { } cells && Cells(anchor.Shape, cells, frame, paint) is { } live)
            return live;
        if (anchor is { Live: true, Cells: null })
            return Grouped(anchor.Shape, frame, paint);
        return Drawn(Renewed(anchor.Look?.Around(anchor.Shape) ?? anchor.Shape), paint, frame.X, frame.Y, frame.Width, frame.Height, anchor.Source);
    }

    /// <summary>A copy of a shape whose texts are what their cells show now.</summary>
    XElement Renewed(XElement shape)
    {
        var copy = new XElement(shape);
        LinkedTexts.Renew(copy, sheet);
        return copy;
    }

    /// <summary>A picture of cells in a frame in points: its fill, the cells, its line; null where the picture the file keeps is shown.</summary>
    List<SceneItem>? Cells(XElement picture, string cells, ObjectFrame frame, SvgPaint paint)
    {
        var nesting = this.nesting ?? (black ? new LiveNesting { BlackAndWhite = true } : null);
        if (LivePictures.Dressed(sheet, picture, cells, nesting, paper) is { } dressed)
        {
            new ObjectFrame(0, 0, 0, 0, frame.Turn, frame.Across, frame.Down).Write(dressed);
            return Drawn(dressed, paint, frame.X, frame.Y, frame.Width, frame.Height);
        }
        // Its image is played into a pixel of the window less than the frame has, at each zoom (measured), as all metafiles are.
        var less = paper || presentation is not { Screen: > 0 and var screen } ? 0 : 0.75 / screen;
        var image = frame with { Width = Math.Max(0, frame.Width - less), Height = Math.Max(0, frame.Height - less) };
        return LivePictures.Draw(sheet, cells, image, LivePictures.Cut(picture), paint, nesting, within, paper) is not { } live ? null
            : [.. Bare(picture, frame, paint, line: false), .. live, .. Bare(picture, frame, paint, line: true)];
    }

    /// <summary>A group with pictures of cells in it: those are painted where the group has them, between what lies beneath and over them.</summary>
    List<SceneItem> Grouped(XElement group, ObjectFrame frame, SvgPaint paint)
    {
        var (items, waiting) = (new List<SceneItem>(), new HashSet<int>());
        var members = Members(group, frame, 0).ToList();
        void Rest()
        {
            if (waiting.Count == 0)
                return;
            var copy = Renewed(group);
            var held = Members(copy, frame, 0).ToList();
            for (var i = 0; i < held.Count; i++)
            {
                if (!waiting.Contains(i))
                    held[i].Shape.Remove();
            }
            items.AddRange(Drawn(copy, paint, frame.X, frame.Y, frame.Width, frame.Height));
            waiting.Clear();
        }
        for (var i = 0; i < members.Count; i++)
        {
            var (shape, at) = members[i];
            if (LivePictures.Reference(shape) is not { } cells || SheetSections.Flag(shape.Descendants(Xdr + "cNvPr").First(), "hidden", false) || Cells(shape, cells, at, paint) is not { } live)
            {
                waiting.Add(i);
                continue;
            }
            Rest();
            items.AddRange(live);
        }
        Rest();
        return items;
    }

    /// <summary>What a group in a frame holds, those of the groups in it in their place, each with the frame it has.</summary>
    static IEnumerable<(XElement Shape, ObjectFrame Frame)> Members(XElement group, ObjectFrame frame, int depth)
    {
        foreach (var member in SheetDrawing.Held(group))
        {
            var at = frame.Out(group, ObjectFrame.Of(member));
            if (member.Name.LocalName != "grpSp" || depth > 50)
                yield return (member, at);
            else
            {
                foreach (var inner in Members(member, at, depth + 1))
                    yield return inner;
            }
        }
    }

    /// <summary>The fill of a picture's frame, or the line around it; nothing for a picture without. A shadow is that of the first of them.</summary>
    List<SceneItem> Bare(XElement picture, ObjectFrame frame, SvgPaint paint, bool line)
    {
        if (picture.Element(Xdr + "spPr") is not { } look || (line ? look.Element(Ns.A + "ln") : look)?.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal)) is not { Name.LocalName: not "noFill" })
            return [];
        look = new XElement(look);
        var filled = line && look.Elements().Any(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal) && e.Name.LocalName != "noFill");
        look.Elements().Where(e => line ? e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal) || filled && e.Name.LocalName is "effectLst" or "effectDag" : e.Name.LocalName == "ln").Remove();
        if (line)
            look.Element(Ns.A + "ln")!.AddBeforeSelf(new XElement(Ns.A + "noFill"));
        // As a picture still: the line of one lies around it (measured), that of a shape on its edge.
        var shape = new XElement(Xdr + "pic", new XElement(Xdr + "nvPicPr", new XElement(Xdr + "cNvPr", new XAttribute("id", "1"), new XAttribute("name", "")), new XElement(Xdr + "cNvPicPr")), new XElement(Xdr + "blipFill"), look);
        // Turned as the picture is, in a group with that.
        (new ObjectFrame(0, 0, 0, 0, frame.Turn, frame.Across, frame.Down)).Write(shape);
        var drawn = Drawn(shape, paint, frame.X, frame.Y, frame.Width, frame.Height);
        // It has lost no image that would have to be told.
        foreach (var box in drawn.OfType<BoxItem>())
            box.Items.RemoveAll(i => i is MissingPictureItem);
        return drawn;
    }

    /// <summary>The items of a shape of the drawing at a rectangle in points.</summary>
    List<SceneItem> Drawn(XElement? shape, SvgPaint paint, double x, double y, double width, double height, string? source = null)
    {
        if (shape == null || black && !BlackShapes.Change(shape))
            return [];
        Presentation(shape);
        Place(shape, x, y, width, height);
        try
        {
            var drawn = Renderer(paint);
            Live(shape);
            if (paper)
                Printing.LinkPlaces.Name(shape, sheet, source ?? part);
            var items = drawn.RenderItems(shape, source ?? part);
            // The charts and the ink among them are drawn in grays; what black shapes and gray pictures are drawn in stays.
            if (black)
                SceneColors.Change(items, SceneColors.Gray, shape.Descendants(Ns.C + "chart").Any() ? null : _ => RgbColor.Black);
            return items;
        }
        catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException or KeyNotFoundException or FormatException)
        {
            return [];
        }
    }

    /// <summary>The lines of a shape's text where it lies on its sheet: each with the way from its own points to the sheet's.</summary>
    /// <param name="shape">The shape, which is changed by it.</param>
    /// <param name="ids">The numbers the lines call the paragraphs by.</param>
    public List<(Matrix Place, PlacesItem Line)> Placed(XElement shape, IReadOnlyDictionary<XElement, int> ids, double left, double top, double width, double height)
    {
        const double Px = 96.0 / 72;
        var paint = new SvgPaint();
        Renderer(paint);
        (presentation!.Paragraphs, presentation.Told) = (ids, true);
        var found = new List<(Matrix, PlacesItem)>();
        Walk(Drawn(shape, paint, left, top, width, height), Matrix.Identity);
        return found;

        void Walk(List<SceneItem> items, Matrix at)
        {
            foreach (var item in items)
            {
                if (item is PlacesItem line)
                    found.Add((Matrix.Scale(1 / Px, 1 / Px).Then(at).Then(Matrix.Scale(Px, Px)), line));
                else if (item is IHoldsItems holder)
                    Walk(holder.Items, item switch
                    {
                        TransformItem turned => at.Then(turned.Transform),
                        BoxItem { Transform: { } placed } => at.Then(placed),
                        SvgGroupItem { Transform: { } flipped } => at.Then(flipped),
                        _ => at,
                    });
            }
        }
    }

    /// <summary>The objects as they were rendered last for a window.</summary>
    readonly Dictionary<Anchor, (double Width, double Height, double Screen, double X, double Y, PatternGrid? Patterns, List<SceneItem> Drawn)> shown = new(ReferenceEqualityComparer.Instance);

    /// <summary>What <see cref="Shown"/> gave last for an object, however large and wherever it was; nothing where it has not been asked for.</summary>
    public List<SceneItem> ShownBefore(Anchor anchor) => shown.TryGetValue(anchor, out var had) ? had.Drawn : [];

    /// <summary>
    /// The items of an anchored object for a window: at a size in points, from the page's corner on or so many points from it, kept until
    /// another size or place is asked for; <paramref name="screen"/> is how many of the screen's pixels their CSS pixels are.
    /// </summary>
    public List<SceneItem> Shown(Anchor anchor, SvgPaint paint, double width, double height, double screen, double x = 0, double y = 0)
    {
        if (shown.TryGetValue(anchor, out var had) && had.Width == width && had.Height == height && had.Screen == screen && had.X == x && had.Y == y && (had.Patterns == null || had.Patterns == paint.Patterns))
            return had.Drawn;
        var patterns = paint.PatternCount;
        Renderer(paint);
        presentation!.Screen = screen;
        // The frame of an embedded object follows the pixels of the screen (see ScreenPainter.Objects).
        var drawn = Render(anchor.Look is { Dash: null } ? anchor with { Look = null } : anchor, paint, x, y, width, height);
        // Patterns lie on the pixels of the screen: what has some is drawn anew where it lies elsewhere on them.
        shown[anchor] = (width, height, screen, x, y, paint.PatternCount > patterns ? paint.Patterns : null, drawn);
        return drawn;
    }

    /// <summary>
    /// The slide renderer the objects are drawn with, in Word's way: a printed page keeps lines and edges where they fall
    /// rather than on a screen's pixels, and charts take the defaults Word and Excel share (10 point texts).
    /// </summary>
    SlideRenderer Renderer(SvgPaint paint)
    {
        if (renderer is { } made && ReferenceEquals(made.Paint, paint))
            return made.Renderer;
        var package = book.Package;
        presentation = new PresentationContext(package, book.Fonts, standIns: book.Said?.StandIns.Where(f => f.Value.Count > 0).ToDictionary(f => f.Key, f => f.Value.ToArray(), StringComparer.OrdinalIgnoreCase), slides: false)
        {
            // The texts of shapes in files of other programs stand as LibreOffice sets them (measured in its PDF files).
            OpenDocument = book.Said != null,
            Word = true, Excel = true, Blends = window, Culture = Language(book.Culture), Glyphs = book.Glyphs, UsedFonts = book.DrawnFonts,
            Date1904 = book.Date1904, Office2007 = book.Office2007,
        };
        live.Clear();
        var workbookPart = package.FirstRelationship("/", "officeDocument")?.Target;
        var theme = book.ThemeShown is { } shown ? Theme.Load(XDocument.Load(new MemoryStream(shown, false)), workbookPart != null && package.FirstRelationship(workbookPart, "theme") is { External: false } themeLink ? themeLink.Target : "")
            : Theme.ExcelDefault();
        var colors = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2",
            ["accent1"] = "accent1", ["accent2"] = "accent2", ["accent3"] = "accent3", ["accent4"] = "accent4",
            ["accent5"] = "accent5", ["accent6"] = "accent6", ["hlink"] = "hlink", ["folHlink"] = "folHlink",
        };
        // A sheet without a drawing may still have objects in its VML, whose pictures name their part themselves.
        var drawn = new SlideRenderer(context = new SlideContext(presentation, part.Length > 0 || workbookPart == null ? part : workbookPart, theme, colors), paint);
        renderer = (paint, drawn);
        return drawn;
    }

    /// <summary>What draws the objects, for one that only asks it how they look.</summary>
    public (PresentationContext Context, SlideRenderer Renderer) Looks()
    {
        var made = Renderer(new SvgPaint());
        return (presentation!, made);
    }

    /// <summary>What lays out the texts of a diagram's shapes in a width, in points.</summary>
    public Func<XElement, double, Text.LaidOutText> Measure()
    {
        Renderer(new SvgPaint());
        var text = new TextRenderer(context!, presentation!.Fonts);
        return (body, width) => text.LayoutCell(body, [], width);
    }

    /// <summary>An object of a drawing as the slide's shape it is drawn as.</summary>
    public static XElement AsSlide(XElement shape) => Presentation(new XElement(shape));

    /// <summary>The same with its box at a place in points.</summary>
    public static XElement AsSlide(XElement shape, double x, double y, double width, double height)
    {
        var made = AsSlide(shape);
        Place(made, x, y, width, height);
        return made;
    }

    /// <summary>The language of the words Excel puts into charts and of their numbers: the workbook's, as in its cells.</summary>
    internal static CultureInfo Language(Culture culture)
    {
        try
        {
            return CultureInfo.GetCultureInfo(culture.Name);
        }
        catch (CultureNotFoundException)
        {
            // A runtime without language data.
            return CultureInfo.CurrentCulture;
        }
    }

    /// <summary>Gives the charts of an object the values of their cells (see ChartValues), each chart part once.</summary>
    /// <param name="all">Those of hidden cells too.</param>
    public void Live(XElement shape, bool all = false)
    {
        var package = book.Package;
        foreach (var chart in shape.Descendants().Where(e => e.Name == Ns.C + "chart" || e.Name == Charts.ExtendedXml.Cx + "chart"))
        {
            if (chart.Attribute(Ns.R + "id")?.Value is { } id && package.Relationship(part, id) is { External: false } link)
                Live(link.Target, chart.Name != Ns.C + "chart", all);
        }
    }

    void Live(string chart, bool extended, bool all = false)
    {
        if (presentation == null || !book.Package.Exists(chart) || !live.Add(chart))
            return;
        try
        {
            var chartPart = presentation.Load(chart);
            if (extended)
                ExtendedValues.Fill(chartPart, sheet);
            else
            {
                ChartValues.Fill(chartPart, sheet, all);
                if (chartPart.Root is { } root)
                    Pivot.PivotCharts.Name(root, book);
                // The shapes in it may show texts of cells, too.
                if (book.Package.FirstRelationship(chart, "chartUserShapes") is { External: false } link && book.Package.Exists(link.Target) && presentation.Load(link.Target).Root is { } shapes)
                    LinkedTexts.Renew(shapes, sheet);
            }
            if (black)
                BlackShapes.Chart(chartPart);
        }
        catch (System.Xml.XmlException)
        {
        }
    }

    /// <summary>The scales of a chart's value axes by the ids of those, as the chart is drawn.</summary>
    internal static IReadOnlyDictionary<int, Pptx.Charts.AxisScale> Scales(Chart chart) => Drawn(chart).Scales;

    /// <summary>The axes of dates of a chart by their ids, with the steps they are drawn with.</summary>
    internal static IReadOnlyDictionary<int, Pptx.Charts.DateAxis> Calendars(Chart chart) => Drawn(chart).Calendars;

    /// <summary>The parts of a chart as it is drawn in a size in points.</summary>
    internal static ChartLayout Layout(Chart chart, double width, double height)
    {
        var drawings = Of(chart.Sheet, "");
        var drawn = drawings.Renderer(new SvgPaint()).Chart(chart.Part, marks: true);
        drawings.Live(chart.Part, chart.Extended);
        return new ChartLayout(chart, drawn.Render(width, height, 0, 0), width, height);
    }

    static Pptx.Charts.ChartRenderer Drawn(Chart chart)
    {
        var drawings = Of(chart.Sheet, "");
        var drawn = drawings.Renderer(new SvgPaint()).Chart(chart.Part);
        drawings.Live(chart.Part, chart.Extended);
        drawn.Render(Math.Max(1, chart.Drawing.Width), Math.Max(1, chart.Drawing.Height), 0, 0);
        return drawn;
    }

    /// <summary>The spreadsheet drawing's elements renamed into PresentationML, whose shapes they mirror.</summary>
    static XElement Presentation(XElement shape)
    {
        foreach (var element in shape.DescendantsAndSelf())
        {
            if (element.Name.Namespace == Xdr || element.Name.Namespace == DrawingInk.Xdr14)
                element.Name = Ns.P + element.Name.LocalName;
        }
        return shape;
    }

    /// <summary>Sets a shape's offset and size (a graphic frame's and ink's own transform, a group's or shape's in its properties).</summary>
    static void Place(XElement element, double x, double y, double w, double h)
    {
        XElement? xfrm;
        if (element.Name == Ns.P + "graphicFrame" || element.Name == Ns.P + "contentPart")
        {
            xfrm = element.Element(Ns.P + "xfrm");
            if (xfrm == null)
                element.Add(xfrm = new XElement(Ns.P + "xfrm"));
        }
        else
        {
            var name = element.Name == Ns.P + "grpSp" ? Ns.P + "grpSpPr" : Ns.P + "spPr";
            var properties = element.Element(name);
            if (properties == null)
                element.Add(properties = new XElement(name));
            xfrm = properties.Element(Ns.A + "xfrm");
            if (xfrm == null)
                properties.AddFirst(xfrm = new XElement(Ns.A + "xfrm"));
        }
        xfrm.Element(Ns.A + "off")?.Remove();
        xfrm.Element(Ns.A + "ext")?.Remove();
        xfrm.AddFirst(new XElement(Ns.A + "off", new XAttribute("x", (long)Math.Round(x * EmuPerPoint)), new XAttribute("y", (long)Math.Round(y * EmuPerPoint))),
            new XElement(Ns.A + "ext", new XAttribute("cx", (long)Math.Round(w * EmuPerPoint)), new XAttribute("cy", (long)Math.Round(h * EmuPerPoint))));
    }

    /// <summary>EMU in pixels of the screen at 100 percent.</summary>
    public static double Pixels(long emu) => emu / EmuPerPixel;

    /// <summary>An offset into a column or row in printer pixels: as much of the printed cell as the EMU are of it on the screen.</summary>
    public static double Offset(long emu, double printed, double screen) => screen <= 0 ? 0 : Math.Min(printed, emu / EmuPerPixel * printed / screen);

    /// <summary>A size in EMU in a device's pixels: its own size on paper, scaled with the sheet (d-objects, d-extent X7), and on the screen.</summary>
    public static double Size(long emu, SheetDevice device) =>
        device.OnPaper ? emu / EmuPerPoint / device.Point * device.Percent / 100 : emu / EmuPerPixel * device.Percent / 100;
}
