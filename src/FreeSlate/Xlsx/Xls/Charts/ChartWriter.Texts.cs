using System.Buffers.Binary;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ChartWriter
    {
        // ------------------------------------------------------------------------------------------------------------
        // Titles

        /// <summary>The text of a kind (1 the title of the chart, 2 to 4 of an axis) among the records of a part.</summary>
        static ChartNode? Label(ChartNode holder, int kind) => holder.All(ChartNode.Text).FirstOrDefault(t => t.First(ChartNode.ObjectLink) is { } link && link.U16(0) == kind);

        /// <param name="usual">The direction such a title has by itself: 0 along the text, 90 upwards.</param>
        XElement? Title(ChartNode holder, int kind, int usual = 0)
        {
            if (Label(holder, kind) is not { } text || text.Bit(24, 6))
                return null;
            var rotation = Turned(text) is var turned && (turned == usual || Older && turned == 0) ? (int?)null : turned;
            var words = Words(text, rotation);
            var title = new XElement(C + "title", words, Layout(text), Value("overlay", ChartExtras.Of(text).Flag(ChartExtras.Overlay) ?? false));
            title.Add(TextGround(text));
            if (words?.Element(C + "rich") == null)
                title.Add(TextLook(text, text, rotation));
            return title;
        }

        /// <summary>The ground of a text: its frame, or nothing, which Excel says with a line of two points that is not drawn.</summary>
        XElement? TextGround(ChartNode text) => text.First(ChartNode.Frame) is { } frame ? Frame(frame, Ground.Label) : Nothing(25400);

        /// <summary>What a text says: words of its own with their looks, or a cell.</summary>
        XElement? Words(ChartNode text, int? rotation)
        {
            var source = text.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 0);
            if (source != null && source.U8(1) == 2 && Reference(source) is { } reference)
                return new XElement(C + "tx", StringReference(reference));
            if (text.First(ChartNode.SeriesText) is not { } said)
                return null;
            var words = Characters(said);
            if (words.Length == 0)
                return null;
            if (text.First(ChartNode.RichTextStream) is { } stream && Markup(stream.Data, 16) is { } given && Renamed(given, "rich") is { } rich)
            {
                Spoken(rich, words);
                return new XElement(C + "tx", rich);
            }
            var font = FontOf(text);
            var color = ColorOf(text);
            var runs = text.First(ChartNode.AlRuns);
            var result = new XElement(C + "rich", Body(rotation), new XElement(A + "lstStyle"));
            // Every run gives its first character and its font; paragraphs end at line feeds.
            var starts = new List<(int At, int Font)>();
            for (var i = 0; runs != null && i < runs.U16(0) && 2 + i * 4 + 4 <= runs.Data.Length; i++)
                starts.Add((runs.U16(2 + i * 4), runs.U16(4 + i * 4)));
            var several = starts.Exists(s => s.Font != font && s.At < words.Length);
            var at = 0;
            foreach (var paragraph in words.Split('\n'))
            {
                var line = new XElement(A + "p", new XElement(A + "pPr", Letters(font, color)));
                Aligned(line.Element(A + "pPr")!, text, rotation);
                var end = at + paragraph.Length;
                while (at < end)
                {
                    var here = starts.LastOrDefault(s => s.At <= at, (At: 0, Font: font)).Font;
                    var next = several ? Math.Min(starts.Where(s => s.At > at).Select(s => s.At).DefaultIfEmpty(end).Min(), end) : end;
                    var look = new XElement(A + "rPr", new XAttribute("lang", "en-US"));
                    // In files before Excel 97 a part of a text has the color of its font (measured).
                    if (several && Letters(here, Older ? null : color) is { } letters)
                        look.Add(letters.Attributes(), letters.Elements().Where(e => e.Name != A + "ea" && !(Older && e.Name == A + "cs")));
                    line.Add(new XElement(A + "r", look, new XElement(A + "t", Printable(words[at..next]))));
                    at = next;
                }
                if (paragraph.Length == 0)
                    line.Add(new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")));
                result.Add(line);
                at = end + 1;
            }
            return new XElement(C + "tx", result);
        }

        /// <summary>
        /// The markup of a text holds signs without meaning in place of its words, as many as there are: the words themselves stand
        /// in the record beside it.
        /// </summary>
        static void Spoken(XElement rich, string words)
        {
            var at = 0;
            foreach (var paragraph in rich.Elements(A + "p"))
            {
                foreach (var part in paragraph.Elements())
                {
                    if (part.Name == A + "br")
                        at++;
                    else if (part.Element(A + "t") is { } run)
                    {
                        var end = Math.Min(at + run.Value.Length, words.Length);
                        run.Value = at < end ? Printable(words[at..end]) : "";
                        at = Math.Max(at, end);
                    }
                }
                at++;
            }
        }

        /// <summary>The characters of a SeriesText record.</summary>
        string Characters(ChartNode text)
        {
            var length = text.U8(2);
            if (owner.book.Version < 0x0600)
            {
                var bytes = text.Data.AsSpan(Math.Min(3, text.Data.Length));
                return (owner.book.Characters ?? System.Text.Encoding.Latin1).GetString(bytes[..Math.Min(length, bytes.Length)]);
            }
            var record = BiffRecord.Over(text.Data, 3, Math.Max(text.Data.Length - 3, 0));
            var wide = (text.U8(3) & 1) != 0;
            var characters = text.Data.AsSpan(Math.Min(4, text.Data.Length));
            return wide ? System.Text.Encoding.Unicode.GetString(characters[..Math.Min(length * 2, characters.Length & ~1)]) : System.Text.Encoding.Latin1.GetString(characters[..Math.Min(length, characters.Length)]);
        }

        /// <summary>A text without the signs markup cannot hold.</summary>
        static string Printable(string text) => ShapeMarkup.Clean(text);

        // ------------------------------------------------------------------------------------------------------------
        // Places

        /// <summary>Where a text or a legend stands: by itself, or where it was moved to.</summary>
        static XElement? Layout(ChartNode part)
        {
            if (part.First(ChartNode.CrtLayout12) is { } given)
                return Manual(given, 18, 26, null);
            // Older files say how far a text was moved from its usual place; beside it stands where it was then, in parts of 4000 (measured
            // against the places Excel writes: within two hundredths).
            return part.Type == ChartNode.Text && (part.U16(28) & 15) == 10 ? Edge(part.I32(8) / 4000.0, part.I32(12) / 4000.0) : null;
        }

        /// <summary>A place measured from the left and the upper edge of the chart.</summary>
        static XElement Edge(double x, double y) => new(C + "layout", new XElement(C + "manualLayout", Value("xMode", "edge"), Value("yMode", "edge"), Real("x", Math.Clamp(x, 0, 1)), Real("y", Math.Clamp(y, 0, 1))));

        /// <summary>A place as newer versions give it: how each of its four numbers is meant, and the numbers.</summary>
        static XElement? Manual(ChartNode record, int modes, int numbers, string? target)
        {
            var layout = new XElement(C + "manualLayout");
            if (target != null)
                layout.Add(Value("layoutTarget", target));
            ReadOnlySpan<string> names = ["x", "y", "w", "h"];
            // 0: by itself; 1: a part of what it would be by itself; 2: a part of the chart.
            for (var i = 0; i < 4; i++)
            {
                if (record.U16(modes + i * 2) == 2)
                    layout.Add(Value(names[i] + "Mode", "edge"));
            }
            for (var i = 0; i < 4; i++)
            {
                if (record.U16(modes + i * 2) != 0 && double.IsFinite(record.Real(numbers + i * 8)))
                    layout.Add(Real(names[i], record.Real(numbers + i * 8)));
            }
            return layout.Elements().Any(e => e.Name != C + "layoutTarget") ? new XElement(C + "layout", layout) : null;
        }

        /// <summary>
        /// Where the points are drawn: as a newer version says it, else where they were when the file was saved, which the group of the
        /// axes tells in parts of 4000, without the labels of the axes. Excel measures those anew and says what comes out.
        /// </summary>
        XElement PlotLayout()
        {
            var automatic = new XElement(C + "layout");
            if (chart.First(ChartNode.CrtLayout12A) is { } given)
                return Manual(given, 26, 34, given.Bit(16, 0) ? "inner" : null) ?? automatic;
            if (chart.First(ChartNode.AxisParent) is not { } axes || axes.I32(10) is not (> 0 and <= 4000) || axes.I32(14) is not (> 0 and <= 4000))
                return automatic;
            return Box("inner", axes, 2);
        }

        /// <summary>A place of an older file: left, top, width and height in parts of 4000 of the chart.</summary>
        static XElement Box(string? target, ChartNode record, int at) => new(C + "layout", new XElement(C + "manualLayout", target != null ? Value("layoutTarget", target) : null, Value("xMode", "edge"), Value("yMode", "edge"),
            Real("x", Math.Clamp(record.I32(at) / 4000.0, 0, 1)), Real("y", Math.Clamp(record.I32(at + 4) / 4000.0, 0, 1)), Real("w", Math.Clamp(record.I32(at + 8) / 4000.0, 0, 1)), Real("h", Math.Clamp(record.I32(at + 12) / 4000.0, 0, 1))));

        /// <summary>How a text or the labels of an axis are turned: up to 90 degrees upwards, above downwards, 255 for letters below each other. Files before Excel 97 know four directions.</summary>
        static int Turned(ChartNode text)
        {
            var (at, first) = text.Type == ChartNode.Tick ? (28, 2) : (30, 8);
            return text.Data.Length >= at + 2 ? text.U16(at) : (text.U16(24) >> first & 7) switch { 1 => 255, 2 => 90, 3 => 180, _ => 0 };
        }

        // ------------------------------------------------------------------------------------------------------------
        // The legend

        /// <summary>
        /// Whether the series of the group a legend belongs to stand on each other, upwards: below the points of such a chart of an older file
        /// the legend is meant to be there, below others it was only moved there (measured with every kind of chart).
        /// </summary>
        bool Stacked(ChartNode found) => chart.All(ChartNode.AxisParent).SelectMany(p => p.All(ChartNode.ChartFormat)).FirstOrDefault(f => f.Nodes.Contains(found)) is { } format
            && (format.First(ChartNode.Bar) is { } bars ? !bars.Bit(4, 0) && (bars.Bit(4, 1) || bars.Bit(4, 2))
                : (format.First(ChartNode.Line) ?? format.First(ChartNode.Area)) is { } lines && (lines.Bit(0, 0) || lines.Bit(0, 1)));

        XElement? Legend()
        {
            ChartNode? found = null;
            foreach (var parent in chart.All(ChartNode.AxisParent))
                found ??= parent.All(ChartNode.ChartFormat).Select(f => f.First(ChartNode.Legend)).FirstOrDefault(l => l != null);
            if (found is not { } legend || legend.Bit(18, 5))
                return null;
            // Newer versions keep the side beside the place. A legend that was moved in an older one stands at the right, but for one
            // below stacks (measured).
            var newer = legend.First(ChartNode.CrtLayout12);
            var below = legend.U8(16) == 7 && legend.I32(4) > 3200 && Stacked(found: legend);
            var side = newer != null ? newer.U16(16) >> 1 & 15 : below ? 0 : legend.U8(16);
            var result = new XElement(C + "legend", Value("legendPos", side switch { 0 => "b", 1 => "tr", 2 => "t", 4 => "l", _ => "r" }));
            result.Add(LegendEntries());
            result.Add(newer != null ? Layout(legend) : legend.I32(8) is > 0 and <= 4000 && legend.I32(12) is > 0 and <= 4000 ? Box(null, legend, 0) : null);
            result.Add(Value("overlay", ChartExtras.Of(legend).Flag(ChartExtras.Overlay) ?? false));
            // Without a frame of its own it has the usual one: white, with a thin black line (measured).
            result.Add(legend.First(ChartNode.Frame) is { } frame ? Frame(frame, Ground.Legend) : new XElement(C + "spPr", Solid(0xFFFFFF), Line(thin, Ground.Legend)));
            var text = legend.First(ChartNode.Text) ?? new ChartNode(ChartNode.Text, new byte[32]);
            result.Add(TextLook(text, legend, null, legend: true));
            return result;
        }
    }
}
