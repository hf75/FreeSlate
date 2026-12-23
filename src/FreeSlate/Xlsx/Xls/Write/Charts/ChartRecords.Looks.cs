using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Lines and fills: as Excel 97 has them, with colors of the palette, and as the markup says them.
    sealed partial class ChartRecords
    {
        /// <summary>The numbers of the colors a chart has where it says none: what draws, and what lies behind.</summary>
        const int Ink = 0x4D, Paper = 0x4E;

        const uint White = 0xFFFFFF;

        /// <summary>What a frame finds itself: its size and its place.</summary>
        const int FindsSize = 1, FindsPlace = 2, Resizes = FindsPlace;

        /// <summary>A line ([MS-XLS] 2.4.156 LineFormat). There are five patterns, three densities of gray and four weights.</summary>
        readonly record struct OldLine(int Index, uint Color, int Pattern, int Weight, int Marks = 0)
        {
            const int NoPattern = 5;

            public static readonly OldLine None = new(Ink, 0, NoPattern, -1, 8);

            public bool Shown => Pattern != NoPattern;

            public void Write(BiffWriter output) => output.Begin(LineFormat).U32(Turned(Color)).U16(Pattern).U16(Weight).U16(Marks).U16(Index).End();

            /// <summary>What the sum over a part takes of its line; one that is not drawn has a pattern of its own there.</summary>
            public void Sum(BiffWriter output) => output.U8(Index).U8(Shown ? Pattern : 0xFF).U8(Weight + 1).U8(Marks & 1).U32(Summed(Color, Index));
        }

        /// <summary>An area ([MS-XLS] 2.4.4 AreaFormat): one color, or none.</summary>
        readonly record struct OldArea(int Fore, uint ForeColor, int Back, uint BackColor, int Pattern, int Marks = 0)
        {
            const int IsAutomatic = 1;

            /// <summary>The area of what has none, a series drawn as a line.</summary>
            public static readonly OldArea Automatic = new(Ink, 0, Ink, 0, 0, IsAutomatic);

            /// <summary>That of a line whose markers have a fill.</summary>
            public static readonly OldArea Marked = new(Ink, 0, Ink, 0, 1);

            public static readonly OldArea Clear = new(Paper, White, Ink, 0, 0);

            public void Write(BiffWriter output) => output.Begin(AreaFormat).U32(Turned(ForeColor)).U32(Turned(BackColor)).U16(Pattern).U16(Marks).U16(Fore).U16(Back).End();

            public void Sum(BiffWriter output)
            {
                if ((Marks & IsAutomatic) == 0)
                    output.U32(Summed(ForeColor, Fore)).U32(Summed(BackColor, Back)).U8(Pattern);
            }
        }

        /// <summary>A color with red in its lowest byte, as records have it.</summary>
        static uint Turned(uint rgb) => (rgb & 0xFF) << 16 | rgb & 0xFF00 | rgb >> 16 & 0xFF;

        /// <summary>A color as sums take it: one that is not Excel's own of its number has a mark, also where the workbook has a palette of its own.</summary>
        static uint Summed(uint rgb, int index) =>
            Turned(rgb) | (index < 64 && (Styles.Palette.Default[index] & 0xFFFFFF) != rgb ? 0xFF00_0000 : 0);

        static uint Bytes(RgbColor color)
        {
            static uint Byte(double part) => (uint)Math.Round(Math.Clamp(part, 0, 1) * 255, MidpointRounding.AwayFromZero);
            return Byte(color.R) << 16 | Byte(color.G) << 8 | Byte(color.B);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Lines

        /// <summary>The element that says how something is filled, among the children of another.</summary>
        static XElement? FillIn(XElement? container) =>
            container?.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill");

        /// <summary>The one color of a line that has several, the first of them.</summary>
        static RgbColor InkOf(XElement fill, ColorContext inks) => fill.Name.LocalName switch
        {
            "gradFill" => ShapeLooks.ColorIn(Children(Child(fill, "gsLst"), "gs").MinBy(s => Number(s, "pos") ?? 0), inks),
            "pattFill" => ShapeLooks.ColorIn(Child(fill, "fgClr"), inks),
            _ => ShapeLooks.ColorIn(fill, inks),
        } ?? RgbColor.Black;

        /// <summary>
        /// The line of a part: its own, or the usual one with the width and the dashes the part says. The color is the
        /// nearest of the palette; what a line is made of, how clear it is and how it ends has no record.
        /// </summary>
        /// <param name="own">What holds the part's own line (c:spPr).</param>
        OldLine LineOf(XElement? own, in ChartPaint usual, int marks = 0)
        {
            var line = Child(own, "ln");
            var (fill, inks) = FillIn(line) is { } said ? (said, colors) : (FillIn(usual.Markup), usual.Colors);
            if (fill == null || fill.Name.LocalName == "noFill")
                return OldLine.None with { Marks = OldLine.None.Marks | marks };
            var index = owner.styles.NearestLine(Bytes(InkOf(fill, inks)));
            const double Thin = 12_700, Medium = 25_400, Thick = 38_100;
            // A line of its own where there usually is none is a point wide.
            var width = Number(line, "w") ?? Number(usual.Markup, "w") ?? Thin;
            var weight = width < Thin ? -1 : width < Medium ? 0 : width < Thick ? 1 : 2;
            var pattern = fill.Name.LocalName == "pattFill" ? Density(BookWriter.Text(fill, "prst")) : (Said(line, "prstDash") ?? Said(usual.Markup, "prstDash")) switch
            {
                "dash" or "lgDash" => 1,
                "dot" or "sysDash" => 2,
                "dashDot" or "lgDashDot" or "sysDashDot" => 3,
                "lgDashDotDot" or "sysDashDotDot" => 4,
                _ => 0,
            };
            return new OldLine(index, owner.styles.Shown(index), pattern, weight, marks);
        }

        /// <summary>The gray that stands for a pattern of a line: dark, medium or light.</summary>
        static int Density(string? pattern) => pattern switch
        {
            "pct75" or "pct80" or "pct90" => 6,
            "pct50" or "pct60" or "pct70" or "pct40" => 7,
            "pct5" or "pct10" or "pct20" or "pct25" or "pct30" => 8,
            _ => 0,
        };

        // ------------------------------------------------------------------------------------------------------------
        // Areas

        /// <summary>
        /// The area of a part: its own, or the usual one. A color the palette does not have, gradients, patterns and
        /// pictures stand in a record beside, which Excel 97 reads, too.
        /// </summary>
        /// <param name="own">What holds the part's own fill (c:spPr).</param>
        /// <param name="usual">The fill of a part that has none.</param>
        /// <param name="frame">Whether it is a part's background and not a series.</param>
        (OldArea Area, ChartFill? Fill) AreaOf(XElement? own, in ChartPaint usual, bool frame, int marks = 0)
        {
            var (fill, inks) = FillIn(own) is { } said ? (said, colors) : (usual.Markup, usual.Colors);
            switch (fill?.Name.LocalName)
            {
                case null or "noFill":
                    return (OldArea.Clear with { Marks = marks }, null);
                case "solidFill" when ShapeLooks.ColorIn(fill, inks) is { } color:
                {
                    var rgb = Bytes(color);
                    // Bars below zero turn to white, which not every palette has.
                    if (color.A >= 1 && owner.styles.InPalette(rgb) is { } same && (marks == 0 || owner.styles.InPalette(White) != null))
                        return (frame ? Solid(same, 0, marks) with { Back = Ink } : Solid(same, owner.styles.White, marks), null);
                    var solid = new ChartFill { [ChartFill.Color] = ChartFill.Exact(rgb), [ChartFill.Opacity] = Clear(color) };
                    return (Solid(owner.styles.NearestFill(rgb), owner.styles.NearestFill(White), marks), solid);
                }
                case "gradFill" when Gradient(fill, inks, marks) is { } gradient:
                    return gradient;
                case "pattFill":
                {
                    // Colors that are not said are the ones a chart draws with.
                    var (ink, ground) = (ShapeLooks.ColorIn(Child(fill, "fgClr"), inks), ShapeLooks.ColorIn(Child(fill, "bgClr"), inks));
                    var pattern = new ChartFill { [ChartFill.Kind] = 1, [ChartFill.Color] = ink is { } i ? ChartFill.Exact(Bytes(i)) : ChartFill.Of(Ink), [ChartFill.Back] = ground is { } g ? ChartFill.Exact(Bytes(g)) : ChartFill.Exact(White) };
                    if (ShapeLooks.Painted(BookWriter.Text(fill, "prst") ?? "pct5") is { } tile && PictureStore.Alone(tile) is { } record)
                        pattern.Picture(record, false);
                    int Index(RgbColor? color, uint none) => owner.styles.NearestFill(color is { } c ? Bytes(c) : none);
                    return (Solid(Index(ink, 0), Index(ground, White), marks), pattern);
                }
                case "blipFill" when PictureOf(fill) is { } data && PictureStore.Alone(data) is { } record:
                {
                    var tiled = Child(fill, "tile") != null;
                    var picture = new ChartFill { [ChartFill.Kind] = tiled ? 2u : 3u, [ChartFill.Color] = ChartFill.Of(Ink), [ChartFill.Back] = ChartFill.Of(WhiteIndex) };
                    if (Number(Child(Child(fill, "blip"), "alphaModFix"), "amt") is >= 0 and < 100_000 and { } clear)
                        picture[ChartFill.Opacity] = Part(clear / 100_000);
                    picture.Picture(record, true);
                    return (new OldArea(Ink, 0, WhiteIndex, White, 1, marks), picture);
                }
                // The fill of a group, which there is none of, and pictures that are not there.
                default:
                    return (Solid(owner.styles.White, owner.styles.White, marks), null);
            }
        }

        /// <summary>White by its number in the palette.</summary>
        const int WhiteIndex = 9;

        /// <summary>A number with sixteen bits for its fraction, as the properties of Office Art have them.</summary>
        static uint Part(double share) => (uint)(int)Math.Clamp(Math.Round(share * 65_536, MidpointRounding.AwayFromZero), int.MinValue, int.MaxValue);

        /// <summary>How opaque a color is, in the 256 steps a color has: 0.75 is written as 0.749.</summary>
        static uint Clear(RgbColor color) => color.A is >= 1 ? 0x10000 : color.A == 0.5 ? 0x8000 : (uint)Math.Round(Math.Clamp(color.A, 0, 1) * 255) * 257;

        OldArea Solid(int fore, int back, int marks) => new(fore, owner.styles.Shown(fore), back, owner.styles.Shown(back), 1, marks);

        (OldArea, ChartFill?)? Gradient(XElement markup, ColorContext inks, int marks)
        {
            var stops = Children(Child(markup, "gsLst"), "gs").Select(s => (At: Math.Clamp((Number(s, "pos") ?? 0) / 100_000, 0, 1), Color: ShapeLooks.ColorIn(s, inks) ?? RgbColor.Black))
                .OrderBy(s => s.At).Take(1000).ToList();
            if (stops.Count == 0)
                return null;
            var (first, last, count) = (stops[0].Color, stops[^1].Color, stops.Count);
            const uint Whole = 100, Half = 50;
            var focus = Whole;
            // A middle between two equal ends has a word of its own.
            if (stops.Count == 3 && stops[0].At == 0 && Math.Abs(stops[1].At - 0.5) < 1e-9 && stops[2].At >= 1 && Bytes(first) == Bytes(last))
            {
                (focus, last) = (Half, stops[1].Color);
                stops = [stops[0], (1, last)];
            }
            else
            {
                // Excel writes no more stops than there were: one put at the beginning pushes out the last.
                if (stops[0].At > 0)
                    stops.Insert(0, (0, first));
                stops = stops.GetRange(0, count);
            }
            var (from, to) = (owner.styles.NearestFill(Bytes(first)), owner.styles.NearestFill(Bytes(last)));
            var fill = new ChartFill { [ChartFill.Focus] = focus };
            var straight = Child(markup, "lin");
            var scaled = straight != null && Flag(straight, "scaled");
            // A gradient at an angle that does not follow the shape has the palette's colors, as Excel writes it.
            (fill[ChartFill.Color], fill[ChartFill.Back]) = straight != null && !scaled ? (ChartFill.Of(from), ChartFill.Of(to)) : (ChartFill.Exact(Bytes(first)), ChartFill.Exact(Bytes(last)));
            // With stops between them the two ends have changed places, as Excel writes them.
            (fill[ChartFill.Opacity], fill[ChartFill.BackOpacity]) = count > 2 ? (Clear(last), Clear(first)) : (Clear(first), Clear(last));
            if (straight != null)
            {
                fill[ChartFill.Kind] = scaled ? 7u : 4u;
                var angle = (90 - (Number(straight, "ang") ?? 0) / 60_000) % 360;
                fill[ChartFill.Angle] = Part(angle < 0 ? angle + 360 : angle);
            }
            else if (Child(markup, "path") is { } path)
            {
                fill[ChartFill.Kind] = BookWriter.Text(path, "path") == "rect" ? 5u : 6u;
                var focal = Child(path, "fillToRect");
                double Side(string name) => Math.Clamp((Number(focal, name) ?? 0) / 100_000, -100, 100);
                (fill[ChartFill.Left], fill[ChartFill.Top], fill[ChartFill.Right], fill[ChartFill.Bottom]) = (Part(Side("l")), Part(Side("t")), Part(1 - Side("r")), Part(1 - Side("b")));
            }
            fill.Stops([.. stops.Select(s => (ChartFill.Exact(Bytes(s.Color)), Part(s.At)))]);
            if (Flag(markup, "rotWithShape"))
                fill.Turns();
            return (new OldArea(from, owner.styles.Shown(from), to, owner.styles.Shown(to), 1, marks), fill);
        }

        /// <summary>The picture a fill shows: one of the chart's, or of the theme's where the fill is.</summary>
        byte[]? PictureOf(XElement fill) =>
            RelationshipId(Child(fill, "blip"), "embed") is { Length: > 0 } id && owner.book.Package.Relationship(FreeSlate.Drawing.Theme.PartOf(fill) ?? part, id) is { External: false } relationship
                && owner.Exists(relationship.Target) ? owner.Bytes(relationship.Target) : null;

        // ------------------------------------------------------------------------------------------------------------
        // Records

        /// <summary>A fill's record; what is longer than two of them goes on in the kind that goes on for all.</summary>
        void Write(ChartFill fill)
        {
            var bytes = fill.ToArray();
            var first = Math.Min(bytes.Length, BiffWriter.Largest);
            output.Record(FillFormat, bytes.AsSpan(0, first));
            if (first < bytes.Length)
                output.Begin(FillFormat).Bytes(bytes.AsSpan(first)).End();
        }

        /// <summary>How a picture lies in what it fills ([MS-XLS] 2.4.194 PicF): stretched, or stacked, each as high as it is or as a number of units.</summary>
        /// <param name="options">What the part says of it (c:pictureOptions).</param>
        void Lies(ChartFill? fill, XElement? options)
        {
            if (fill is not { IsPicture: true })
                return;
            const int Stretched = 1, Stacked = 2, Scaled = 3;
            var kind = Said(options, "pictureFormat") switch { "stack" => Stacked, "stackScale" => Scaled, _ => fill[ChartFill.Kind] == 2 ? Stacked : Stretched };
            var sides = (Says(options, "applyToEnd", true) ? 0x200 : 0) | (Says(options, "applyToFront", true) ? 0x400 : 0) | (Says(options, "applyToSides", true) ? 0x800 : 0);
            Nest(() => output.Begin(PictureFormat).U16(kind).U16(0).U16(sides).F64(kind == Scaled && Amount(options, "pictureStackUnit") is > 0 and { } unit ? unit : 1).End());
        }

        /// <summary>What a part's own markup says of its looks, with the sum over the records before it.</summary>
        /// <param name="context">Which of the looks of the element it is.</param>
        /// <param name="own">The markup (c:spPr); null for a part that looks as its chart's style says.</param>
        /// <param name="symbol">The marker, where its colors count and not those of the area.</param>
        void LookStream(int context, XElement? own, OldLine? line, OldArea? area = null, ChartFill? fill = null, Symbol? symbol = null)
        {
            var summed = new BiffWriter();
            line?.Sum(summed);
            if (symbol is { } marker)
                summed.U32(Summed(marker.InsideColor, marker.Inside)).U32(Summed(marker.EdgeColor, marker.Edge)).U8(area?.Pattern ?? 0);
            else
            if (fill != null)
                fill.Sum(summed);
            else
                area?.Sum(summed);
            var markup = Markup(own, "spPr");
            Later(ShapeMarkup).U16(context).U16(0).U32(StyleTable.Sum(summed.Written)).I32(markup.Length).Bytes(markup).End();
        }

        /// <summary>
        /// Whether a part has no looks at all, neither a fill nor a line nor effects, which the older records say as well: only
        /// charts with a part for their style have markup for it then (measured with 75 axes and 200 labels).
        /// </summary>
        bool HasNoLooks(XElement? shape) => shape != null && shape.Elements().Select(e => e.Name.LocalName).SequenceEqual(["noFill", "ln", "effectLst"])
            && Child(shape, "ln") is { HasAttributes: false } line && line.Elements().Select(e => e.Name.LocalName).SequenceEqual(["noFill"]) && Child(shape, "effectLst") is { HasElements: false }
            && StylePart("dataLabel") == null;

        /// <summary>A part of a chart's markup as a document of its own: its root and what is in it are of DrawingML.</summary>
        /// <param name="words">What becomes of its texts.</param>
        static byte[] Markup(XElement? element, string name, Func<string, string>? words = null) => Markup(element, name, "a", DrawingNamespace, words);

        static byte[] Markup(XElement? element, string name, string prefix, string space, Func<string, string>? words = null)
        {
            if (element == null)
                return [];
            const int Deepest = 64;
            XElement Copy(XElement from, XName to, int depth)
            {
                var copy = new XElement(to);
                foreach (var attribute in from.Attributes())
                {
                    if (attribute.IsNamespaceDeclaration)
                        continue;
                    // The one picture there can be stands beside.
                    if (attribute.Name.NamespaceName.Length == 0)
                        copy.Add(new XAttribute(attribute.Name, attribute.Value));
                    else if (attribute.Name.LocalName is "embed" or "link")
                        copy.Add(new XAttribute(XNamespace.Xmlns + "r", Relationships), new XAttribute(Relationships + attribute.Name.LocalName, "rId1"));
                }
                foreach (var node in from.Nodes())
                {
                    if (node is XElement child && child.Name.Namespace == A && child.Name.LocalName != "extLst" && depth < Deepest)
                        copy.Add(Copy(child, child.Name, depth + 1));
                    else if (node is XText text && !from.HasElements)
                        copy.Add(new XText(words != null && from.Name.LocalName == "t" ? words(text.Value) : text.Value));
                }
                return copy;
            }
            var root = Copy(element, (XNamespace)space + name, 0);
            root.Add(new XAttribute(XNamespace.Xmlns + prefix, space));
            return Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n" + root.ToString(SaveOptions.DisableFormatting).Replace(" />", "/>", StringComparison.Ordinal));
        }

        static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>The frame of a part: its line and its area, and whether it finds its size and place itself.</summary>
        /// <param name="own">The part's own looks (c:spPr).</param>
        /// <param name="finds">What it finds itself.</param>
        /// <param name="context">What the frame is around: 0 for texts and legends, 1 for the plot area, 2 for the chart.</param>
        /// <param name="marks">What the area says beside its colors.</param>
        /// <param name="bare">Whether the area is clear whatever the part says, as under the table of values.</param>
        void FrameOf(XElement? own, in ChartPaint line, in ChartPaint area, int finds, int context, XElement? options = null, int marks = 0, bool bare = false)
        {
            const int Shadowed = 4, Kind = 7, IsAutomatic = 1;
            output.Begin(Frame).U16(IsShadowed(own) ? Shadowed : 0).U16(finds).End();
            var edge = LineOf(own, line);
            var (ground, fill) = bare ? (OldArea.Clear with { Pattern = 1, Marks = IsAutomatic }, null) : AreaOf(own, area, true, marks);
            Nest(() =>
            {
                edge.Write(output);
                ground.Write(output);
                if (fill != null)
                    Write(fill);
                Lies(fill, options);
                LookStream(0, own, edge, ground, fill);
            }, Kind, context);
        }
    }
}
