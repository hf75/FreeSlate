using System.Buffers.Binary;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ChartWriter
    {
        /// <summary>What a look belongs to, which decides what stands for the colors the file leaves to the program.</summary>
        enum Ground { Chart, Plot, Table, Legend, Wall, Label, Bar, Series, Points }

        // ------------------------------------------------------------------------------------------------------------
        // The markup newer versions keep in the file

        /// <summary>
        /// The look a newer version of Excel gave as markup for one part of what a node stands for; an element without
        /// anything in it where it left all to the program, null where the file has none.
        /// </summary>
        static XElement? Stream(ChartNode node, int part)
        {
            foreach (var record in node.All(ChartNode.ShapePropsStream))
            {
                if (record.U16(12) == part)
                    return Stale(node, part, record) || Markup(record.Data, 20) is not { } markup || NamesPart(markup) ? null : markup;
            }
            return null;
        }

        /// <summary>
        /// Whether some markup names a picture by its relationship, which the stream does not have: the picture itself stands in
        /// the older records (GelFrame), from which the look comes then, without the picture.
        /// </summary>
        static bool NamesPart(XElement markup) => markup.DescendantsAndSelf().Attributes().Any(a => a.Name.NamespaceName == OfficeRelationships);

        /// <summary>Whether the older records beside some markup say something else by now, and count. Fills of Office Art are not compared: their sums go over all they say.</summary>
        static bool Stale(ChartNode node, int part, ChartNode stream)
        {
            if (node.First(ChartNode.GelFrame) != null)
                return false;
            switch (node.Type)
            {
                case ChartNode.Frame or ChartNode.DropBar:
                    return !ChartSums.Fits(stream, node.First(ChartNode.LineFormat), node.First(ChartNode.AreaFormat));
                case ChartNode.DataFormat:
                    return part == 0 && !ChartSums.Fits(stream, node.First(ChartNode.LineFormat), node.First(ChartNode.AreaFormat));
                case ChartNode.Axis:
                    var line = node.Behind(ChartNode.AxisLine, n => n.U16(0) == part);
                    return !ChartSums.Fits(stream, line?.Type == ChartNode.LineFormat ? line : null, part == 3 ? node.First(ChartNode.AreaFormat) : null);
                case ChartNode.ChartFormat:
                    line = node.Behind(ChartNode.CrtLine, n => n.U16(0) == part switch { 2 => 3, 3 => 2, _ => part });
                    return !ChartSums.Fits(stream, line?.Type == ChartNode.LineFormat ? line : null, null);
                default:
                    return false;
            }
        }

        /// <summary>The look a newer version gave a text, of which the older records say the same.</summary>
        /// <param name="holder">What holds the markup.</param>
        /// <param name="text">What says how the text stands: a Text or a Tick.</param>
        /// <param name="along">How texts of this kind stand along their line and across it, where the record does not say it.</param>
        XElement? TextStream(ChartNode holder, ChartNode text, ChartNode? font, (int Along, int Across)? stands = null)
        {
            if (holder.First(ChartNode.TextPropsStream) is not { } record)
                return null;
            if (font != null && owner.styles.Font(font.U16(0)) is { } look)
            {
                var color = look.Color is >= 0 and < 64 ? PaletteColor(look.Color) : 0;
                var tick = text.Type == ChartNode.Tick;
                var (along, across) = stands ?? (text.U8(0), text.U8(1));
                if (!ChartSums.Fits(record, look, color, tick ? text.U16(28) : text.U16(30), (tick ? text.U8(3) : text.U16(2)) == 1, along, across, (tick ? text.U16(24) : text.U16(28)) >> 14))
                    return null;
            }
            return Markup(record.Data, 16);
        }

        /// <summary>
        /// The markup a record holds behind its length; null for one that is none or that goes deeper than any look does.
        /// Nothing at all stands for a part whose look the program chooses, and counts more than what the older records say (measured).
        /// </summary>
        static XElement? Markup(byte[] data, int at)
        {
            if (at + 4 > data.Length)
                return null;
            var length = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at));
            if (length == 0)
                return new XElement(A + "nothing");
            if (length > data.Length - at - 4)
                return null;
            return Markup(new MemoryStream(data, at + 4, (int)length));
        }

        static XElement? Markup(MemoryStream bytes)
        {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 4_000_000 };
            try
            {
                using (var reader = XmlReader.Create(bytes, settings))
                {
                    while (reader.Read())
                    {
                        if (reader.Depth > 64)
                            return null;
                    }
                }
                bytes.Position = 0;
                using (var reader = XmlReader.Create(bytes, settings))
                    return XElement.Load(reader);
            }
            catch (XmlException)
            {
                return null;
            }
        }

        /// <summary>Markup of the file under the name it has in a chart's part; null where the program decides, while an empty one stands for itself.</summary>
        static XElement? Renamed(XElement markup, string name) => markup.Name.LocalName == "nothing" ? null
            : new XElement(C + name, markup.Attributes().Where(a => !a.IsNamespaceDeclaration || a.Value != A.NamespaceName && a.Value != C.NamespaceName), markup.Elements());

        // ------------------------------------------------------------------------------------------------------------
        // Lines and fills

        /// <summary>The look of a part: as a newer version gave it, else as the older records say.</summary>
        XElement? Look(XElement? stream, ChartNode? line, ChartNode? area, ChartNode? gel, Ground ground)
        {
            if (stream != null)
                return Renamed(stream, "spPr");
            if (line == null && area == null)
                return null;
            return new XElement(C + "spPr", area != null ? Fill(area, gel, ground) : null, line != null ? Line(line, ground) : null);
        }

        /// <summary>The look of a part without a frame: Excel says the width a line had that is not drawn (measured).</summary>
        static XElement Nothing(int width) => new(C + "spPr", new XElement(A + "noFill"), new XElement(A + "ln", new XAttribute("w", Text(width)), new XElement(A + "noFill")));

        XElement? Frame(ChartNode frame, Ground ground)
        {
            var look = Look(Stream(frame, 0), frame.First(ChartNode.LineFormat), frame.First(ChartNode.AreaFormat), frame.First(ChartNode.GelFrame), ground);
            // A frame with a shadow.
            if (look != null && frame.U16(0) == 4 && Stream(frame, 0) == null)
                look.Add(new XElement(A + "effectLst", new XElement(A + "outerShdw", new XAttribute("dist", "35921"), new XAttribute("dir", "2700000"), new XAttribute("algn", "br"), Color(0))));
            return look;
        }

        static XElement Color(uint rgb) => new(A + "srgbClr", new XAttribute("val", rgb.ToString("X6", CultureInfo.InvariantCulture)));
        static XElement Solid(uint rgb) => new(A + "solidFill", Color(rgb));

        /// <summary>A color as the file has it: red, green, blue.</summary>
        static uint Rgb(ChartNode node, int at) => (uint)(node.U8(at) << 16 | node.U8(at + 1) << 8 | node.U8(at + 2));

        /// <summary>A color of the workbook's palette.</summary>
        uint PaletteColor(int index) =>
            index switch
            {
                >= 8 and < 64 when owner.book.Palette is { } palette && index - 8 < palette.Length => palette[index - 8],
                >= 0 and < 64 => Styles.Palette.Default[index],
                _ => 0,
            };

        /// <summary>A line as it is where the file says nothing of it: thin and black.</summary>
        static readonly ChartNode thin = new(ChartNode.LineFormat, [0, 0, 0, 0, 0, 0, 0xFF, 0xFF, 9, 0, 0x4D, 0]);

        XElement Line(ChartNode line, Ground ground)
        {
            var (pattern, weight, color) = (line.U16(4), line.I16(6), Rgb(line, 0));
            if (line.Bit(8, 0))
                (pattern, weight, color) = (0, -1, 0);
            var none = pattern == 5;
            // Lines that are not drawn have a width too, which says what they would go around (measured).
            var width = none ? ground switch { Ground.Chart => 12700, Ground.Points => 38100, _ => 25400 } : weight switch { -1 => 3175, 1 => 25400, 2 => 38100, _ => 12700 };
            var result = new XElement(A + "ln", new XAttribute("w", Text(width)));
            if (none)
                result.Add(new XElement(A + "noFill"));
            else if (pattern is >= 6 and <= 8)
                result.Add(new XElement(A + "pattFill", new XAttribute("prst", pattern switch { 6 => "pct75", 7 => "pct50", _ => "pct25" }), new XElement(A + "fgClr", Color(color)), new XElement(A + "bgClr", Color(0xFFFFFF))),
                    new XElement(A + "prstDash", new XAttribute("val", "solid")));
            else
                result.Add(Solid(color), new XElement(A + "prstDash", new XAttribute("val", pattern switch { 1 => "lgDash", 2 => "sysDash", 3 => "lgDashDot", 4 => "lgDashDotDot", _ => "solid" })));
            return result;
        }

        /// <summary>The patterns of cells, in the order of their numbers from 2.</summary>
        static readonly string[] patterns =
            ["pct50", "pct70", "pct25", "dkHorz", "dkVert", "dkDnDiag", "dkUpDiag", "smCheck", "trellis", "ltHorz", "ltVert", "ltDnDiag", "ltUpDiag", "smGrid", "openDmnd", "pct20", "pct10"];

        XElement Fill(ChartNode area, ChartNode? gel, Ground ground)
        {
            var (pattern, fore, back) = (area.U16(8), Rgb(area, 0), Rgb(area, 4));
            // What is left to the program is white, but for the walls of a chart in space, which are gray (measured).
            if (area.Bit(10, 0))
                (pattern, fore) = (1, ground == Ground.Wall ? 0xC0C0C0u : 0xFFFFFF);
            if (pattern == 0)
                return new XElement(A + "noFill");
            if (gel != null && Gel(gel) is { } given)
                return given;
            if (pattern == 1)
                return Solid(fore);
            return new XElement(A + "pattFill", new XAttribute("prst", patterns[Math.Min(pattern - 2, patterns.Length - 1)]), new XElement(A + "fgClr", Color(fore)), new XElement(A + "bgClr", Color(back)));
        }

        /// <summary>A fill of Office Art ([MS-XLS] 2.4.130): a gradient, a pattern, a picture; its tables stand in the record one after the other.</summary>
        XElement? Gel(ChartNode gel)
        {
            var properties = new ArtProperties();
            var data = gel.Data.AsSpan();
            for (var at = 0; at + 8 <= data.Length;)
            {
                var (kind, type, length) = (gel.U16(at), gel.U16(at + 2), BinaryPrimitives.ReadUInt32LittleEndian(data[(at + 4)..]));
                at += 8;
                if (length > data.Length - at)
                    break;
                if (type is 0xF00B or 0xF122)
                    properties.Add(data.Slice(at, (int)length), kind >> 4);
                at += (int)length;
            }
            return properties.Has(0x180) || properties.Has(0x181) ? XElement.Parse("<fill" + DrawingNamespaces + ">" + Art.Fill(properties) + "</fill>").Elements().FirstOrDefault() : null;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Texts

        /// <summary>The look of texts as markup: by the font of the workbook, its color, and how the text is turned.</summary>
        XElement Letters(int font, uint? color, bool legend = false)
        {
            var look = owner.styles.Font(font) ?? new XlsFont();
            var height = Math.Clamp(look.Height, 20, 8191);
            // A legend's letters are smaller than the file says, cut to a twentieth of a point (measured: 9.5 points are 8.7, 9.75 are 8.95).
            if (legend)
                height = height * 92 / 100;
            var result = new XElement(A + "defRPr",
                new XAttribute("sz", Text(Math.Max(height * 5, 100))),
                new XAttribute("b", look.Weight >= 600 ? "1" : "0"),
                new XAttribute("i", look.Italic ? "1" : "0"),
                new XAttribute("u", look.Underline switch { 1 or 0x21 => "sng", 2 or 0x22 => "dbl", _ => "none" }),
                new XAttribute("strike", look.Strike ? "sngStrike" : "noStrike"),
                new XAttribute("baseline", look.Script switch { 1 => "30000", 2 => "-25000", _ => "0" }),
                Solid(color ?? (look.Color is >= 0 and < 64 ? PaletteColor(look.Color) : 0)));
            var name = FreeSlate.Xlsx.Strings.XString.Encode(look.Name);
            foreach (var kind in (ReadOnlySpan<string>)["latin", "ea", "cs"])
                result.Add(new XElement(A + kind, new XAttribute("typeface", name)));
            return result;
        }

        /// <summary>The direction of a text: up to 90 degrees upwards, those above downwards, 255 for letters under each other; null for one that is as usual.</summary>
        static XElement Body(int? rotation)
        {
            var body = new XElement(A + "bodyPr");
            if (rotation is { } turned)
            {
                body.Add(new XAttribute("rot", Text(turned switch { <= 90 => -60000L * turned, <= 180 => 60000L * (turned - 90), _ => 0 })));
                body.Add(new XAttribute("vert", turned == 255 ? "wordArtVert" : "horz"));
            }
            return body;
        }

        static XElement Texts(XElement body, XElement letters) => new(C + "txPr", body, new XElement(A + "lstStyle"),
            new XElement(A + "p", new XElement(A + "pPr", letters), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));

        /// <summary>The look of the text a record of a text stands for.</summary>
        /// <param name="streams">What holds the look as a newer version gave it.</param>
        XElement? TextLook(ChartNode text, ChartNode streams, int? rotation, bool legend = false)
        {
            if (TextStream(streams, text, text.First(ChartNode.FontX), streams == text ? null : (0, 0)) is { } given)
                return Renamed(given, "txPr");
            var result = Texts(Body(rotation), Letters(FontOf(text), ColorOf(text), legend));
            Aligned(result.Element(A + "p")!.Element(A + "pPr")!, text, rotation);
            return result;
        }

        /// <summary>
        /// A paragraph says that it stands in the middle where the text is turned otherwise than usual, or where the file
        /// tells the direction it is read in, which then goes with it (measured).
        /// </summary>
        static void Aligned(XElement paragraph, ChartNode text, int? rotation)
        {
            var reading = text.U16(28) >> 14;
            if (rotation == null && reading == 0)
                return;
            paragraph.Add(new XAttribute("algn", text.U8(0) switch { 1 => "l", 3 => "r", 4 => "just", _ => "ctr" }));
            if (reading != 0)
                paragraph.Add(new XAttribute("rtl", reading == 2 ? "1" : "0"));
        }

        /// <summary>The font of a text: its own, else that of the texts of the chart.</summary>
        int FontOf(ChartNode text) => text.First(ChartNode.FontX)?.U16(0) ?? DefaultText(2)?.First(ChartNode.FontX)?.U16(0) ?? 0;

        static uint? ColorOf(ChartNode text) => text.Bit(24, 0) ? null : Rgb(text, 4);

        /// <summary>The text that says how those of a kind look that have no look of their own.</summary>
        ChartNode? DefaultText(int kind)
        {
            // Older files keep it with a group of series.
            foreach (var holder in Older ? [chart, .. chart.All(ChartNode.AxisParent).SelectMany(p => p.All(ChartNode.ChartFormat))] : (IEnumerable<ChartNode>)[chart])
            {
                if (holder.Behind(ChartNode.DefaultText, n => n.U16(0) == kind) is { Type: ChartNode.Text } text)
                    return text;
            }
            return null;
        }

        /// <summary>The look of all texts of the chart.</summary>
        XElement? ChartText()
        {
            var text = DefaultText(2);
            if (text != null && TextStream(chart, text, text.First(ChartNode.FontX), (0, 0)) is { } given)
                return Renamed(given, "txPr");
            // A file that says nothing of them means the workbook's font in black (measured).
            return Texts(Body(null), text != null ? Letters(FontOf(text), ColorOf(text)) : Letters(0, 0));
        }
    }
}
