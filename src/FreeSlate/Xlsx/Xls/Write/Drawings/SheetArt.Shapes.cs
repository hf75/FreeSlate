using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Shapes, connectors and groups.
    sealed partial class SheetArt
    {
        const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        /// <summary>The namespaces whose content is taken before what stands there for programs that do not know them.</summary>
        static readonly HashSet<string> Taken =
        [
            "http://schemas.microsoft.com/office/drawing/2010/main",
        ];

        /// <summary>The kind of frame that holds a newer chart: a waterfall, a map, a histogram and the like.</summary>
        const string NewCharts = "http://schemas.microsoft.com/office/drawing/2014/chartex";

        /// <summary>English Metric Units in a pixel of the screen.</summary>
        const double EmuPerPixel = 9525;

        /// <summary>How deep groups may stand in groups.</summary>
        const int Deepest = 64;

        const int Rotation = 0x004, Protection = 0x07F, TextMarks = 0x0BF, Path = 0x17F, FillMarks = 0x1BF, Style = 0x303, ShapeMarks = 0x33F, CalloutMarks = 0x37F,
            Name = 0x380, Description = 0x381, Link = 0x382, Tip = 0x38D, Kept = 0x3A9, GroupMarks = 0x3BF;

        /// <summary>The drawing's part.</summary>
        string part = "";

        /// <summary>Where a shape stands: its place, how large it is in EMU, and what Excel keeps with its anchor.</summary>
        /// <param name="Anchor">The anchor; null for a shape of a group.</param>
        /// <param name="Cells">Its cells as an .xlsx counts them.</param>
        /// <param name="Flags">Whether it is locked and printed, as Obj has it.</param>
        readonly record struct Stand(Spot Spot, double Width, double Height, XElement? Anchor, ShapePackage.Place Cells, int Flags, int Depth = 0);

        /// <summary>The markup a shape was chosen from where the drawing has several for it.</summary>
        sealed record Alternatives(XElement Markup);

        /// <summary>The objects of the sheet's drawing.</summary>
        public void Objects()
        {
            if (sheet.Part == null || owner.Related(sheet.Part, "drawing") is not { } name || owner.Markup(name) is not { } root)
                return;
            part = name;
            Choose(root);
            foreach (var anchor in root.Elements())
            {
                if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor") || Full)
                    continue;
                if (anchor.Elements().FirstOrDefault(IsObjectElement) is not { } element || StandOf(anchor) is not { } stand)
                    continue;
                // It lies at the edge then, as wide or high as nothing.
                if (stand.Cells.Row >= Rows || stand.Cells.Column >= Columns)
                    Lost(CompatibilityProblem.CellsBeyondSheet, CompatibilityLoss.Content, stand);
                Object(element, stand);
            }
        }

        static bool IsObjectElement(XElement element) => element.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp";

        /// <summary>
        /// Puts in the place of alternatives what is written: what stands there for programs that do not know the newer
        /// markup, which is what those that read this format show; where nothing does, the markup itself if it is known.
        /// The alternatives stay with the shape for its package. The newer charts go altogether, as with Excel, which writes
        /// not even what stands for them.
        /// </summary>
        void Choose(XElement root)
        {
            XNamespace mc = Compatibility;
            foreach (var alternate in root.Descendants(mc + "AlternateContent").Reverse().ToList())
            {
                if (alternate.Descendants().Any(e => e.Name.LocalName == "graphicData" && BookWriter.Text(e, "uri") == NewCharts))
                {
                    Lost(CompatibilityProblem.LaterCharts, CompatibilityLoss.Content, alternate.Parent is { } anchor ? StandOf(anchor) : null);
                    alternate.Remove();
                    continue;
                }
                var instead = alternate.Element(mc + "Fallback");
                var chosen = instead?.HasElements == true ? instead : alternate.Elements(mc + "Choice").FirstOrDefault(c =>
                    (BookWriter.Text(c, "Requires") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).All(p => c.GetNamespaceOfPrefix(p) is { } ns && Taken.Contains(ns.NamespaceName)));
                if (chosen != null && chosen.Elements().FirstOrDefault(IsObjectElement) is { } shape)
                    shape.AddAnnotation(new Alternatives(new XElement(alternate)));
                alternate.ReplaceWith(chosen?.Nodes() ?? []);
            }
        }

        // ------------------------------------------------------------------------------------------------------------
        // Places

        /// <summary>Where an anchor puts its object; null for an anchor that says nothing.</summary>
        Stand? StandOf(XElement anchor)
        {
            var settings = Child(anchor, "clientData");
            var flags = 0x6000 | (Flag(settings, "fLocksWithSheet", true) ? 0x01 : 0) | (Flag(settings, "fPrintsWithSheet", true) ? 0x10 : 0);
            long Marker(XElement? marker, string name, long least, long most) =>
                long.TryParse(Child(marker, name)?.Value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var value) ? Math.Clamp(value, least, most) : 0;
            const long Far = 100_000_000_000;
            var (from, to, size) = (Child(anchor, "from"), Child(anchor, "to"), Child(anchor, "ext"));
            var (width, height) = (Math.Clamp(Number(size, "cx") ?? 0, 0, Far), Math.Clamp(Number(size, "cy") ?? 0, 0, Far));
            var (column, columnOffset, row, rowOffset) = ((int)Marker(from, "col", 0, Grid.Columns - 1), Marker(from, "colOff", 0, Far), (int)Marker(from, "row", 0, Grid.Rows - 1), Marker(from, "rowOff", 0, Far));
            int toColumn, toRow;
            long toColumnOffset, toRowOffset;
            var moving = 0;
            switch (anchor.Name.LocalName)
            {
                case "twoCellAnchor" when from != null && to != null:
                    moving = Text(anchor, "editAs") switch { "oneCell" => 2, "absolute" => 3, _ => 0 };
                    (toColumn, toColumnOffset) = ((int)Marker(to, "col", 0, Grid.Columns - 1), Marker(to, "colOff", 0, Far));
                    (toRow, toRowOffset) = ((int)Marker(to, "row", 0, Grid.Rows - 1), Marker(to, "rowOff", 0, Far));
                    width = Between(column, columnOffset, toColumn, toColumnOffset, Columns, Wide);
                    height = Between(row, rowOffset, toRow, toRowOffset, Rows, High);
                    break;
                case "absoluteAnchor" when Child(anchor, "pos") is { } corner && size != null:
                    moving = 3;
                    (column, columnOffset) = Cell(0, (long)Math.Clamp(Number(corner, "x") ?? 0, 0, Far), Columns, Wide);
                    (row, rowOffset) = Cell(0, (long)Math.Clamp(Number(corner, "y") ?? 0, 0, Far), Rows, High);
                    goto default;
                case "oneCellAnchor" when from != null && size != null:
                    moving = 2;
                    goto default;
                default:
                    if (size == null)
                        return null;
                    (toColumn, toColumnOffset) = Cell(column, columnOffset + (long)width, Columns, Wide);
                    (toRow, toRowOffset) = Cell(row, rowOffset + (long)height, Rows, High);
                    break;
            }
            var cells = new ShapePackage.Place(column, columnOffset, row, rowOffset, toColumn, toColumnOffset, toRow, toRowOffset, moving);
            return new Stand(SpotOf(cells, moving), width, height, anchor, cells, flags);
        }

        /// <summary>
        /// A place in the format's own parts of cells, within the columns and rows it has. Excel counts in whole pixels here
        /// (measured: 98,765 EMU, 10.4 pixels, in a column of 64 become 160 of 1,024) against the row's height in points as it
        /// is, not as it is shown (977,900 EMU, 103 pixels, in a row of 122 points become 162 of 256). A corner that lies beyond
        /// its cell stays so, where it is drawn at the cell's end; only that on the right and below of a shape that grows with
        /// its cells goes no farther than 1,024 parts, of a row, too.
        /// </summary>
        /// <param name="beyond">Whether it does with such a shape, too, as with notes and controls.</param>
        Spot SpotOf(in ShapePackage.Place cells, int moving, bool beyond = false)
        {
            static (int, int) Within(int cell, long offset, int count, int parts, Func<int, double> pixels, bool ends)
            {
                if (cell >= count)
                    return (count - 1, parts);
                var size = pixels(cell);
                var into = Math.Round(offset / EmuPerPixel, MidpointRounding.AwayFromZero);
                return (cell, size <= 0 ? 0 : (int)Math.Clamp(Math.Round(into / size * parts, MidpointRounding.AwayFromZero), 0, ends ? 1024 : short.MaxValue));
            }
            var ends = !beyond && moving == 0;
            var (left, leftPart) = Within(cells.Column, cells.ColumnOffset, Columns, 1024, Wide, false);
            var (top, topPart) = Within(cells.Row, cells.RowOffset, Rows, 256, Height, false);
            var (right, rightPart) = Within(cells.ToColumn, cells.ToColumnOffset, Columns, 1024, Wide, ends);
            var (bottom, bottomPart) = Within(cells.ToRow, cells.ToRowOffset, Rows, 256, Height, ends);
            return new Spot(false, moving, left, leftPart, top, topPart, right, rightPart, bottom, bottomPart);
        }

        /// <summary>A row's height in pixels, with their fractions where its points make some.</summary>
        double Height(int row) => Unit is { } all ? all.Height : Screen.ScreenHeight(row) is > 0 and var shown ? sheet.Cells.Row(row) is { } line && !double.IsNaN(line.Height) ? line.Height * 96 / 72 : shown : 0;

        /// <summary>How far it is, in EMU, from a place in one cell to one in a later.</summary>
        static double Between(int from, long offset, int to, long toOffset, int count, Func<int, double> pixels)
        {
            double sum = toOffset - offset;
            for (var i = from; i < Math.Min(to, count); i++)
                sum += pixels(i) * EmuPerPixel;
            return Math.Max(0, sum);
        }

        /// <summary>The cell a distance from the start of a cell reaches, and how far into it.</summary>
        static (int Cell, long Offset) Cell(int first, long distance, int count, Func<int, double> pixels)
        {
            var (cell, left) = (first, Math.Max(0, distance));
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

        /// <summary>Where a shape of a group stands: its rectangle in the group's coordinates, as wide as high when it lies on its side.</summary>
        static Stand Inside(XElement? transform, in Stand group)
        {
            var (at, size) = (Child(transform, "off"), Child(transform, "ext"));
            const double Far = 1e9;
            double Within(XElement? element, string name) => Math.Clamp(Number(element, name) ?? 0, -Far, Far);
            var (x, y, width, height) = (Within(at, "x"), Within(at, "y"), Math.Max(0, Within(size, "cx")), Math.Max(0, Within(size, "cy")));
            var (left, top, right, bottom) = (x, y, x + width, y + height);
            if (OnSide(transform))
                (left, top, right, bottom) = (x + (width - height) / 2, y + (height - width) / 2, x + (width + height) / 2, y + (height + width) / 2);
            static int Whole(double value) => (int)Math.Round(value, MidpointRounding.AwayFromZero);
            return new Stand(Spot.Of(Whole(left), Whole(top), Whole(right), Whole(bottom)), width, height, null, default, group.Flags, group.Depth + 1);
        }

        static double Turned(XElement? transform)
        {
            var angle = (Number(transform, "rot") ?? 0) / 60_000 % 360;
            return angle < 0 ? angle + 360 : angle;
        }

        /// <summary>Whether a shape is turned nearer to its side than to standing: its place is then that of the shape lying.</summary>
        static bool OnSide(XElement? transform) => Turned(transform) is >= 45 and < 135 or >= 225 and < 315;

        // ------------------------------------------------------------------------------------------------------------
        // Objects

        void Object(XElement element, in Stand stand)
        {
            if (Full || stand.Depth > Deepest)
                return;
            if (StandsFor(element) is { } old)
            {
                Object(old, stand.Spot, element);
                return;
            }
            switch (element.Name.LocalName)
            {
                case "sp" or "cxnSp":
                    ShapeOf(element, stand);
                    break;
                case "grpSp":
                    GroupOf(element, stand);
                    break;
                case "pic":
                    PictureOf(element, stand);
                    break;
                case "graphicFrame" when !onChart && owner.ChartIn(part, element) is { } chart:
                    ChartOf(element, chart, stand);
                    break;
                case "graphicFrame" when element.Descendants().FirstOrDefault(e => e.Name.LocalName == "relIds") is { } names:
                    DiagramOf(element, names, stand);
                    break;
            }
        }

        /// <summary>The element of an object that says its name and what a click on it does.</summary>
        static XElement? Facts(XElement? element) => Child(element?.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal)), "cNvPr");

        /// <summary>Turns and flips a shape; gives the flags of the flips. The angle counts before a flip, so that one flip turns it round.</summary>
        static int Turn(ShapeProperties properties, XElement? transform, bool always = false)
        {
            var (across, over) = (Flag(transform, "flipH"), Flag(transform, "flipV"));
            var angle = Turned(transform);
            if (across != over)
                angle = angle == 0 ? 0 : 360 - angle;
            if (angle > 180)
                angle -= 360;
            if (angle != 0 || always)
                properties.Set(Rotation, (int)Math.Round(angle * 65_536));
            return (across ? FlippedH : 0) | (over ? FlippedV : 0);
        }

        /// <summary>
        /// How large a shape is: as its own markup says, which for one that lies on its side is not the size of its place, else as
        /// its place says (measured: the proportions of an arrow in a frame that says 2,880,000 by 720,000 follow the shape's own
        /// 2,293,620 by 579,120).
        /// </summary>
        static (double Width, double Height) SizeOf(XElement? transform, in Stand stand)
        {
            var size = Child(transform, "ext");
            var (width, height) = (Number(size, "cx") ?? 0, Number(size, "cy") ?? 0);
            return width > 0 || height > 0 ? (Math.Clamp(width, 0, 1e9), Math.Clamp(height, 0, 1e9)) : OnSide(transform) ? (stand.Height, stand.Width) : (stand.Width, stand.Height);
        }

        void ShapeOf(XElement element, in Stand stand)
        {
            var connector = element.Name.LocalName == "cxnSp";
            var (own, style) = (Child(element, "spPr"), Child(element, "style"));
            var transform = Child(own, "xfrm");
            var (width, height) = SizeOf(transform, stand);
            var id = NewShape();
            var properties = new ShapeProperties();
            var flags = Turn(properties, transform);
            var words = connector ? null : ShapeWords.Read(Child(element, "txBody"), style, owner.styles, Colors);
            var looks = Looks(properties);

            // The form: a number where Office Art has one, else the outline itself.
            var custom = Child(own, "custGeom");
            var guides = Child(Child(own, "prstGeom"), "avLst");
            var preset = Text(Child(own, "prstGeom"), "prst") ?? "rect";
            var settings = element.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName is "cNvSpPr" or "cNvCxnSpPr");
            var form = custom != null ? null : ShapeForms.Of(preset);
            var (number, kind) = form switch
            {
                null => words != null ? (ShapeForms.Free, 30) : (ShapeForms.Freeform, 9),
                { Number: ShapeForms.Rectangle } when Flag(settings, "txBox") => (ShapeForms.TextBox, 6),
                { Number: ShapeForms.Rectangle } => (ShapeForms.Rectangle, 2),
                { Number: ShapeForms.Ellipse } => (ShapeForms.Ellipse, 3),
                { Number: ShapeForms.Line } => (ShapeForms.Line, 1),
                _ => (form.Number, 30),
            };
            var lost = false;
            if (words?.Path is { } path && ShapeForms.Of(path) is { } run)
            {
                (number, kind) = (run.Number, 30);
                ShapeForms.Set(properties, run, path, words.PathGuides, width, height);
                // The letters are what is filled and lined.
                (own, style) = (words.Letters, null);
            }
            else if (form != null)
                ShapeForms.Set(properties, form, preset, guides, width, height);
            else if ((custom != null ? GeometryDefinition.Parse(custom) : PresetGeometries.Get(preset)) is { } outline)
            {
                ShapePath.Set(properties, outline, custom != null ? [] : GuidesOf(guides), width, height, words != null);
                lost = custom == null;
            }
            if (number is >= 41 and <= 52)
                properties.Marks(CalloutMarks, preset.EndsWith('3') ? 0x000C_000Cu : 0x0004_0004u);
            if (connector)
            {
                flags |= IsConnector;
                properties.Set(Style, preset.StartsWith("bent", StringComparison.Ordinal) ? 1 : preset.StartsWith("curved", StringComparison.Ordinal) ? 2 : 0);
                if (number == ShapeForms.Line)
                    properties.Marks(Path, 0x0001_0000);
                var (start, end) = (Child(settings, "stCxn"), Child(settings, "endCxn"));
                connections.Add((id, Text(start, "id"), Whole(start, "idx") ?? 0, Text(end, "id"), Whole(end, "idx") ?? 0));
            }
            looks.Fill(own, style);
            looks.Line(own, style, open: form == null || number is ShapeForms.Line, locked: Flag(Child(settings, connector ? "cxnSpLocks" : "spLocks"), "noChangeArrowheads"));
            Gray(properties, own);
            looks.Effects(own, style);
            looks.Solid(own);
            if (words != null)
                words.Set(properties, id);
            else if (!connector)
                properties.Marks(TextMarks, 0x001F_0018);
            var facts = Facts(element);
            var link = Text(element, "textlink") is { Length: > 0 } source && words is { Path: null } ? owner.ObjectFormula(source, index) : null;
            lost |= Named(properties, facts, Text(element, "macro"), stand, Child(settings, connector ? "cxnSpLocks" : "spLocks"));
            if (lost || looks.Lost || words != null)
                Keep(properties, element, stand);
            byte[]? text = null;
            if (words != null)
            {
                var output = new BiffWriter();
                words.Write(output, link, Flag(element, "fLocksText", true));
                text = output.ToArray();
            }
            Remember(facts, id);
            Add(id, number, flags | Typed, properties, stand.Spot, Known(kind, FlagsOf(element, stand), o => Macro(o, Text(element, "macro"))), text);
        }

        static IEnumerable<Guide> GuidesOf(XElement? list) => Children(list, "gd").Select(g => new Guide(Text(g, "name") ?? "", Text(g, "fmla") ?? "")).ToList();

        /// <summary>What a shape looks like, its pictures those of the drawing or, in a style, of the theme.</summary>
        ShapeLooks Looks(ShapeProperties properties)
        {
            int Named(string id, XElement fill) => owner.Picture(FreeSlate.Drawing.Theme.PartOf(fill) ?? part, id);
            return new ShapeLooks(properties, Colors, Named, owner.art.Pictures.Add);
        }

        static int FlagsOf(XElement element, in Stand stand) => stand.Flags | (Flag(element, "fPublished") ? 0x08 : 0);

        void Remember(XElement? facts, int id)
        {
            if (!within && Text(facts, "id") is { } name)
                known.TryAdd(name, id);
        }

        /// <summary>A group: a container that begins with the group itself, whose coordinates its shapes count in.</summary>
        /// <param name="diagram">The diagram whose shapes these are; null for a group of the drawing's own.</param>
        void GroupOf(XElement element, in Stand stand, Diagram? diagram = null)
        {
            var own = Child(element, "grpSpPr");
            var transform = Child(own, "xfrm");
            var id = NewShape();
            var at = Open(Group);
            var properties = new ShapeProperties();
            var flags = Turn(properties, transform, always: true);
            var facts = Facts(element);
            var locks = Child(Child(element.Elements().FirstOrDefault(), "cNvGrpSpPr"), "grpSpLocks");
            properties.Marks(Protection, 0x0004_0004);
            var lost = Named(properties, facts, null, stand, locks);
            // A fill for all shapes of the group and effects of the whole are only in the markup.
            if (diagram != null)
                Keep(properties, diagram.Element, stand, diagram.Drawn);
            else if (lost || own?.Elements().Any(e => e.Name.LocalName is not ("xfrm" or "noFill" or "extLst") && (e.HasElements || e.HasAttributes)) == true)
                Keep(properties, element, stand);
            var (corner, size) = (Child(transform, "chOff"), Child(transform, "chExt"));
            const double Far = 1e9;
            static int Within(double? value) => (int)Math.Round(Math.Clamp(value ?? 0, -Far, Far), MidpointRounding.AwayFromZero);
            var (x, y) = (Within(Number(corner, "x")), Within(Number(corner, "y")));
            var frame = (x, y, x + Within(Number(size, "cx") ?? stand.Width), y + Within(Number(size, "cy") ?? stand.Height));
            Remember(facts, id);
            Add(id, 0, flags | IsGroup, properties, stand.Spot, Known(0, FlagsOf(element, stand), o => o.U16(6).U16(2).U16(0)), frame: frame);
            var outside = (around, part, within);
            around = id;
            if (diagram != null)
                (part, within) = (diagram.Part ?? part, true);
            foreach (var child in element.Elements().Where(IsObjectElement))
            {
                var place = child.Name.LocalName switch { "grpSp" => Child(Child(child, "grpSpPr"), "xfrm"), "graphicFrame" => Child(child, "xfrm"), _ => Child(Child(child, "spPr"), "xfrm") };
                Object(child, Inside(place, stand));
            }
            (around, part, within) = outside;
            Close(at);
        }

        // ------------------------------------------------------------------------------------------------------------
        // What all objects have

        /// <summary>
        /// Name, alternative text, whether it is hidden, what a click does and what the user may not do to it; whether
        /// something of that is only in the markup.
        /// </summary>
        bool Named(ShapeProperties properties, XElement? facts, string? macro, in Stand stand, XElement? locks)
        {
            if (Text(facts, "name") is { Length: > 0 } name)
                properties.Text(Name, name);
            var text = Text(facts, "descr");
            if (text is { Length: > 0 })
                properties.Text(Description, text);
            else if (facts?.Descendants().Any(e => e.Name.LocalName == "decorative" && Flag(e, "val")) == true)
                // What Excel says of a picture that means nothing.
                properties.Text(Description, "\"\"");
            properties.Marks(GroupMarks, Flag(facts, "hidden") ? 0x0002_0002u : 0x0002_0000u);
            var click = Child(facts, "hlinkClick");
            var linked = click != null && Address(properties, click);
            if (linked || macro is { Length: > 0 })
            {
                properties.Marks(GroupMarks, 0x0008_0008);
                if (!stand.Spot.Equals(default))
                    properties.Marks(FillMarks, 0x0001_0001);
            }
            if (locks != null)
                Locked(properties, locks);
            return Text(facts, "title") is { Length: > 0 };
        }

        /// <summary>How a shape is painted where there are no colors (bwMode).</summary>
        static void Gray(ShapeProperties properties, XElement? own)
        {
            string[] kinds = ["clr", "auto", "gray", "ltGray", "invGray", "grayWhite", "blackGray", "blackWhite", "black", "white", "hidden"];
            if (Text(own, "bwMode") is { } mode && Array.IndexOf(kinds, mode) is >= 0 and not 1 and var kind)
                properties.Set(0x304, kind);
        }

        /// <summary>What the user may not do to an object. All of it counts as soon as one thing is said.</summary>
        static void Locked(ShapeProperties properties, XElement locks)
        {
            uint Of(params (string Name, int Bit)[] all) => all.Aggregate(0u, (sum, one) => sum | (Flag(locks, one.Name) ? 1u << one.Bit : 0));
            switch (locks.Name.LocalName)
            {
                case "grpSpLocks":
                    if (!locks.HasAttributes)
                        return;
                    properties.Marks(Protection, 0x01E5_0000 | Of(("noGrp", 0), ("noResize", 2), ("noSelect", 5), ("noMove", 6), ("noChangeAspect", 7), ("noRot", 8)));
                    if (Flag(locks, "noUngrp"))
                        properties.Marks(Protection, 0x0200_0200, recent: true);
                    break;
                case "picLocks":
                    if (!locks.HasAttributes)
                        return;
                    properties.Marks(Protection, 0x01FB_0000 | Of(("noGrp", 0), ("noAdjustHandles", 1), ("noEditPoints", 3), ("noCrop", 4), ("noSelect", 5), ("noMove", 6), ("noChangeAspect", 7), ("noRot", 8)));
                    properties.Marks(ShapeMarks, 0x0008_0000 | Of(("noChangeShapeType", 3)));
                    break;
                default:
                    if (!locks.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Value is "1" or "true"))
                        return;
                    properties.Marks(Protection, 0x01EF_0000 | Of(("noGrp", 0), ("noAdjustHandles", 1), ("noTextEdit", 2), ("noEditPoints", 3), ("noSelect", 5), ("noMove", 6), ("noChangeAspect", 7), ("noRot", 8)));
                    properties.Marks(ShapeMarks, 0x0008_0000 | Of(("noChangeShapeType", 3)));
                    break;
            }
        }

        /// <summary>Keeps an object's own markup with it.</summary>
        /// <param name="more">The name of a relationship that belongs to it although its markup does not say so.</param>
        void Keep(ShapeProperties properties, XElement element, in Stand stand, string? more = null)
        {
            if (within)
                return;
            (double, double)? room = stand.Anchor == null || onChart ? null : OnSide(Child(Child(element, "grpSpPr"), "xfrm")) ? (stand.Height, stand.Width) : (stand.Width, stand.Height);
            var package = ShapePackage.Build(element, element.Annotation<Alternatives>()?.Markup, stand.Anchor, stand.Cells, room, more, id => owner.book.Package.Relationship(part, id),
                owner.book.Package.Relationships, name => owner.Exists(name) ? (owner.Bytes(name), owner.book.Package.ContentType(name)) : null);
            if (package == null)
                return;
            properties.Data(Kept, package);
            Lost(CompatibilityProblem.LaterShapes, CompatibilityLoss.OtherPrograms, stand);
        }

        /// <summary>Tells what the format does not hold of an object, with the cells it lies over.</summary>
        void Lost(CompatibilityProblem problem, CompatibilityLoss loss, Stand? stand)
        {
            RangeRef? cells = null;
            // Where it ends with a cell, the next is not one of its own.
            if (!onChart && stand is { Anchor: not null, Cells: var place })
                cells = new RangeRef(new CellRef(place.Row, place.Column), new CellRef(place.ToRow > place.Row && place.ToRowOffset == 0 ? place.ToRow - 1 : place.ToRow,
                    place.ToColumn > place.Column && place.ToColumnOffset == 0 ? place.ToColumn - 1 : place.ToColumn));
            owner.Lost(problem, loss, sheet, cells);
        }

        /// <summary>The macro a click on the object starts.</summary>
        void Macro(BiffWriter output, string? macro)
        {
            if (owner.MacroFormula(macro, index) is { } formula)
            {
                output.U16(0x04);
                ShapeWords.ObjectFormula(output, formula);
            }
        }
    }
}
