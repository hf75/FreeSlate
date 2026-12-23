using System.Buffers.Binary;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Texts: titles, labels and what they look like.
    sealed partial class ChartRecords
    {
        /// <summary>A font as the chart says it, and its number in the file.</summary>
        readonly record struct ChartFont(CellFont Font, int Number);

        /// <summary>What the marks of a text say beside where its color comes from ([MS-XLS] 2.4.324 Text).</summary>
        const int IsAutomatic = 0x10, IsMade = 0x20, IsGone = 0x40, ShowsKey = 2, ShowsValue = 4, ShowsBoth = 0x800, ShowsPercent = 0x1000, ShowsSize = 0x2000, ShowsCategory = 0x4000;

        /// <summary>Places of a text by their numbers: the usual one, and one the user moved it to.</summary>
        const int UsualPlace = 0, Moved = 0xA;

        /// <summary>How a text stands ([MS-XLS] 2.4.324 Text): what it shows, how its lines are aligned, how it is turned.</summary>
        /// <param name="Marks">What it shows and how it was made.</param>
        readonly record struct Standing(int Marks, int Along = 2, int Across = 2, int Turn = 0, int Place = UsualPlace, bool Covers = false, int Reading = 0)
        {
            /// <summary>The kind of turn beside its angle: stacked letters, or a quarter up or down.</summary>
            public int Quarter => Turn switch { Stacked => 1, 90 => 2, 180 => 3, _ => 0 };

            public const int Stacked = 0xFF;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Fonts

        /// <summary>The size of a chart's texts that name none, in points.</summary>
        const double UsualSize = 10;

        ChartFont? usualFont;

        /// <summary>The font of what does not say one: that of the chart's text, 10 points of the theme's font for running text.</summary>
        ChartFont Usual => usualFont ??= FontOf(Child(space, "txPr"), null);

        /// <summary>The font of a text: what its first paragraph says over another.</summary>
        /// <param name="words">The text or the settings of one (c:rich, c:txPr).</param>
        /// <param name="under">The font it changes; null for the one charts begin with.</param>
        ChartFont FontOf(XElement? words, CellFont? under)
        {
            return Numbered(Changed(under ?? Beginning, Child(Child(Child(words, "p"), "pPr"), "defRPr")));
        }

        CellFont? beginning;

        /// <summary>The font charts begin with: that of the style, over it that of the style's part, which Excel 2013 began to write (measured: 9 points for its pies).</summary>
        CellFont Beginning
        {
            get
            {
                if (beginning != null)
                    return beginning;
                beginning = new CellFont { Name = colors.Theme.MinorLatin, Size = UsualSize, Family = 0, Charset = 0, Color = StyleColor.FromRgb(Bytes(style.Text)) };
                if (StylePart("chartArea") is { } said)
                {
                    beginning = Changed(beginning, Child(said, "defRPr"));
                    if (style.Number == ChartStyle.Usual && ShapeLooks.ColorIn(Child(said, "fontRef"), colors) is { } ink)
                        beginning = beginning with { Color = StyleColor.FromRgb(Bytes(ink)) };
                }
                return beginning;
            }
        }

        ChartFont Numbered(CellFont font) => new(font, owner.styles.Font(font));

        /// <summary>A font with what the settings of a run say of it.</summary>
        CellFont Changed(CellFont font, XElement? run)
        {
            if (run == null)
                return font;
            const double Smallest = 1, Largest = 409;
            if (Number(run, "sz") is > 0 and { } size)
                font = font with { Size = Math.Clamp(size / 100, Smallest, Largest) };
            if (BookWriter.Text(run, "b") != null)
                font = font with { Bold = Flag(run, "b") };
            if (BookWriter.Text(run, "i") != null)
                font = font with { Italic = Flag(run, "i") };
            if (BookWriter.Text(run, "u") is { } line)
                font = font with { Underline = line switch { "none" => UnderlineStyle.None, "dbl" or "wavyDbl" => UnderlineStyle.Double, _ => UnderlineStyle.Single } };
            if (BookWriter.Text(run, "strike") is { } strike)
                font = font with { Strike = strike != "noStrike" };
            if (Number(run, "baseline") is { } raised)
                font = font with { VerticalAlign = raised > 0 ? FontVerticalAlign.Superscript : raised < 0 ? FontVerticalAlign.Subscript : FontVerticalAlign.Baseline };
            if (BookWriter.Text(Child(run, "latin"), "typeface") is { Length: > 0 } face && colors.Theme.ResolveTypeface(face) is { Length: > 0 } family)
                font = font with { Name = family };
            if (FillIn(run) is { } fill && fill.Name.LocalName != "noFill")
                font = font with { Color = StyleColor.FromRgb(Bytes(InkOf(fill, colors))) };
            return font;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Records

        /// <summary>The record of a text: its color, by the palette, and how it stands. Its place is in the record behind it.</summary>
        void Letters(in ChartFont font, in Standing standing)
        {
            const int Clear = 1, Opaque = 2, FromLeft = -42, FromTop = -74;
            var ink = owner.styles.FontShown(font.Number);
            output.Begin(Text).U8(standing.Along).U8(standing.Across).U16(standing.Covers ? Opaque : Clear).U32(Turned(owner.styles.Shown(ink))).I32(FromLeft).I32(FromTop).I32(0).I32(0);
            output.U16(standing.Marks | standing.Quarter << 8).U16(ink).U16(standing.Place | standing.Reading << 14).U16(standing.Turn).End();
        }

        /// <summary>What is a part's source: its name, its values, its categories or the sizes of its bubbles.</summary>
        const int NameSource = 0, ValueSource = 1, CategorySource = 2, SizeSource = 3;

        /// <summary>Where a source comes from: made by Excel, typed, or cells.</summary>
        const int Found = 0, Typed = 1, FromCells = 2;

        /// <summary>Where a part of the chart comes from ([MS-XLS] 2.4.29 BRAI).</summary>
        /// <param name="formula">The cells, as tokens.</param>
        /// <param name="format">The number format of what it shows.</param>
        /// <param name="own">Whether that is the chart's and not the cells'.</param>
        void From(int what, int kind, FormulaTokens? formula = null, int format = 0, bool own = false) =>
            output.Begin(Source).U8(what).U8(kind).U16(own ? 1 : 0).U16(format).U16(formula?.Parsed.Length ?? 0).Bytes(formula?.Parsed).End();

        /// <summary>A text a source shows, always two bytes to a character.</summary>
        void Shown(string text) => output.Begin(SeriesText).U16(0).ShortText(SheetRecords.Cut(text, 255), true).End();

        /// <summary>What a text is the text of ([MS-XLS] 2.4.180 ObjectLink).</summary>
        void Belongs(int to, int first = 0, int second = 0) => output.Begin(ObjectLink).U16(to).U16(first).U16(second).End();

        // ------------------------------------------------------------------------------------------------------------
        // Sums

        /// <summary>What a sum takes of a font: all but whether it is bold, which its weight says, and underlined.</summary>
        void Sum(BiffWriter summed, int number, uint? color = null)
        {
            const int ItalicMark = 2, StrikeMark = 8;
            var font = owner.styles.FontData(number);
            static int U16(ReadOnlySpan<byte> record, int at) => BinaryPrimitives.ReadUInt16LittleEndian(record[at..]);
            var marks = U16(font, 2);
            var name = font[16..];
            if ((font[15] & 1) != 0)
                summed.Bytes(name);
            else
                summed.Characters(Encoding.Latin1.GetString(name), true);
            summed.I32(U16(font, 0)).I32(((marks & ItalicMark) != 0 ? 2 : 0) | ((marks & StrikeMark) != 0 ? 0x80 : 0)).U16(U16(font, 6)).U16(U16(font, 8)).U8(font[10]).U8(font[11]).U8(font[12]).U8(0);
            var ink = owner.styles.FontShown(number);
            summed.U32(color ?? Summed(owner.styles.Shown(ink), ink));
        }

        const uint ClearGround = 0x10D, OpaqueGround = 0x20D;

        /// <summary>
        /// Whether a text says no more than the record of a font and that of a text can: every setting of one and none other,
        /// a color of the palette and one typeface for all scripts, as charts have it that came out of the older format.
        /// Those have no markup.
        /// </summary>
        bool IsOlder(XElement? words)
        {
            string[] settings = ["sz", "b", "i", "u", "strike", "baseline"], inner = ["solidFill", "latin", "ea", "cs"];
            if (words == null || Child(words, "bodyPr") is { } place && (place.HasElements || place.Attributes().Any(a => a.Name.LocalName is not ("rot" or "vert"))) || Child(words, "lstStyle") is { HasElements: true })
                return false;
            bool IsWhole(XElement run, bool all) =>
                settings.All(s => run.Attribute(s) != null) && run.Attributes().All(a => settings.Contains(a.Name.LocalName) || a.Name.LocalName is "lang" or "altLang")
                && BookWriter.Text(run, "u") is "none" or "sng" or "dbl" && BookWriter.Text(run, "strike") is "noStrike" or "sngStrike" && Number(run, "baseline") is 0 or 30_000 or -25_000
                && run.Elements().Select(e => e.Name.LocalName).SequenceEqual(all ? inner : ["solidFill", "latin"])
                && Child(Child(run, "solidFill"), "srgbClr") is { HasElements: false } color && ShapeLooks.ColorOf(color, colors) is var ink && owner.styles.InPalette(Bytes(ink)) != null
                && run.Elements().Skip(1).Select(e => BookWriter.Text(e, "typeface")).Distinct().Count() == 1;
            foreach (var paragraph in Children(words, "p"))
            {
                if (Child(paragraph, "pPr") is not { HasAttributes: false } begins || begins.Elements().Count() != 1 || Child(begins, "defRPr") is not { } usual || !IsWhole(usual, true))
                    return false;
                foreach (var run in paragraph.Elements().Skip(1).Select(e => e.Name.LocalName == "endParaRPr" ? e : Child(e, "rPr")).OfType<XElement>())
                {
                    if ((run.HasElements || run.Attributes().Any(a => a.Name.LocalName is not ("lang" or "altLang"))) && !IsWhole(run, false))
                        return false;
                }
            }
            return true;
        }

        /// <summary>A text's own looks as markup (c:txPr), with the sum over its font and how it stands.</summary>
        /// <param name="always">Whether the markup is there also where the older records say all of it.</param>
        void TextStream(XElement? own, in ChartFont font, in Standing standing, bool always = false)
        {
            if (!always && IsOlder(own))
                return;
            var summed = new BiffWriter();
            Sum(summed, font.Number);
            summed.U32(standing.Covers ? OpaqueGround : ClearGround).U8(standing.Turn).I32(standing.Along).I32(standing.Across).U8(standing.Reading);
            var markup = Markup(own, "txPr");
            Later(TextMarkup).U32(StyleTable.Sum(summed.Written)).I32(markup.Length).Bytes(markup).End();
        }

        /// <summary>
        /// A typed text with its paragraphs and runs (c:rich), each as long as it is and its letters replaced: they stand in
        /// the record of the text.
        /// </summary>
        void RichStream(XElement own, in ChartFont font, in Standing standing, string text, List<(int At, int Font)> runs, bool title)
        {
            if (IsOlder(own))
                return;
            const uint Fixed = 0x1000;
            var summed = new BiffWriter();
            Sum(summed, font.Number);
            summed.U32(standing.Covers ? OpaqueGround : ClearGround).U32((uint)standing.Turn << 3 | (title ? 0 : Fixed) | (uint)standing.Along << 19 | (uint)standing.Across << 22);
            summed.U8(3 | Typed << 2 | NameSource << 4).U8(0).Characters(text, true);
            foreach (var (at, number) in runs)
            {
                summed.U16(at);
                Sum(summed, number);
            }
            // A run without letters does not belong there: with one Excel leaves out the whole chart without a word (measured).
            var said = new XElement(own);
            foreach (var run in said.Descendants().Where(e => e.Name.LocalName is "r" or "fld" && Child(e, "t")?.Value is null or "").ToList())
            {
                var paragraph = run.Parent!;
                run.Remove();
                if (paragraph.Elements().All(e => e.Name.LocalName == "pPr"))
                    paragraph.Add(new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")));
            }
            var markup = Markup(said, "richFrt", t => new string('x', t.Length));
            Later(RichMarkup).U32(StyleTable.Sum(summed.Written)).I32(markup.Length).Bytes(markup).End();
        }

        // ------------------------------------------------------------------------------------------------------------
        // What a text says

        /// <summary>A typed text: its letters and where its fonts begin.</summary>
        /// <param name="rich">The text (c:rich).</param>
        /// <param name="usual">The font of a run that says nothing.</param>
        (string Text, List<(int At, int Font)> Runs, ChartFont First) Read(XElement rich, CellFont usual)
        {
            const int Most = 255;
            var text = new StringBuilder();
            var runs = new List<(int At, int Font)>();
            ChartFont? first = null;
            var level = Child(Child(Child(rich, "lstStyle"), "lvl1pPr"), "defRPr");
            var paragraphs = 0;
            foreach (var paragraph in Children(rich, "p"))
            {
                if (paragraphs++ > 0)
                    text.Append('\n');
                var font = Changed(Changed(usual, level), Child(Child(paragraph, "pPr"), "defRPr"));
                var started = false;
                foreach (var part in paragraph.Elements())
                {
                    var words = part.Name.LocalName switch { "r" or "fld" => Child(part, "t")?.Value.ReplaceLineEndings("\n") ?? "", "br" => "\n", _ => "" };
                    if (words.Length == 0 || text.Length >= Most)
                        continue;
                    var number = Numbered(part.Name.LocalName == "br" ? font : Changed(font, Child(part, "rPr")));
                    if (part.Name.LocalName != "br" || !started)
                    {
                        first ??= number;
                        // Each paragraph begins its font anew.
                        if (runs.Count == 0 || !started || runs[^1].Font != number.Number)
                            runs.Add((text.Length, number.Number));
                        started = true;
                    }
                    text.Append(words);
                }
            }
            return (SheetRecords.Cut(text.ToString(), Most), runs, first ?? Numbered(usual));
        }

        /// <summary>How a text is turned: 0 to 90 degrees up, 91 to 180 down by as many less 90, or its letters one below the other.</summary>
        static int Turned(XElement? place, int usual)
        {
            if (BookWriter.Text(place, "vert") is { } flow)
            {
                if (flow is "wordArtVert" or "wordArtVertRtl" or "mongolianVert")
                    return Standing.Stacked;
                if (flow == "vert270")
                    return 90;
                if (flow is "vert" or "eaVert")
                    return 180;
            }
            if (Number(place, "rot") is not { } angle)
                return usual;
            var degrees = (int)Math.Round(Math.Clamp(angle / 60_000, -90, 90));
            return degrees <= 0 ? -degrees : degrees + 90;
        }

        /// <summary>How the lines of a text are aligned, and how it lies in its frame: in the middle, but for a title that says otherwise.</summary>
        static (int Along, int Across) Lies(XElement? words, bool title)
        {
            var settings = Child(Child(words, "p"), "pPr");
            var along = BookWriter.Text(settings, "algn") switch { "l" => 1, "r" => 3, "just" or "justLow" => 4, "dist" or "thaiDist" => 7, _ => 2 };
            return (along, title ? BookWriter.Text(Child(words, "bodyPr"), "anchor") switch { "t" => 1, "b" => 3, _ => 2 } : 2);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Titles

        /// <summary>What a title or a label of its own is, for the records that say so.</summary>
        /// <param name="Link">The number of what it belongs to.</param>
        /// <param name="Context">What it belongs to for the later versions, with its number.</param>
        readonly record struct Owned(int Link, int Context, int First = 0, int Second = 0);

        /// <summary>A title of the chart or of an axis.</summary>
        /// <param name="title">Its markup; null for the one a chart with a single series has without a word.</param>
        /// <param name="turn">How it is turned where it does not say.</param>
        /// <param name="made">The text it shows where it has none of its own.</param>
        void Title(XElement? title, in Owned owned, int turn)
        {
            const int ChartTitle = 1;
            var isChart = owned.Link == ChartTitle;
            var usual = Usual.Font with { Bold = true, Size = isChart && Child(space, "txPr") == null ? TitleSize : Usual.Font.Size };
            var words = Child(title, "tx");
            var rich = Child(words, "rich");
            var look = Child(title, "txPr");
            var place = Child(rich ?? look, "bodyPr");
            turn = Turned(place, turn);
            var (along, across) = Lies(rich ?? look, true);
            var layout = LayoutOf(title);
            var linked = rich == null ? Child(words, "strRef") : null;
            var typed = rich != null || linked != null;
            const int Upright = 8;
            var standing = new Standing((typed ? 0 : IsAutomatic) | (turn == Standing.Stacked ? Upright : 0), along, across, turn, Moved);
            var text = "";
            List<(int At, int Font)> runs = [];
            var font = FontOf(look, usual);
            if (rich != null)
            {
                // A text that leaves open what its paragraphs begin with has the size of texts in shapes, for the title of an axis, too.
                const double InShapes = 18;
                (text, runs, var first) = Read(rich, Child(Child(rich, "p"), "pPr") == null ? usual with { Bold = false, Size = InShapes } : usual);
                if (runs.Count <= 1)
                    font = first;
                else
                    font = Usual;
            }
            else if (linked != null)
                text = CacheOf(linked).FirstOrDefault().Text ?? "";
            Written(title, owned, font, standing, layout, text, runs, rich, linked, look, Offset(layout, text, font, isChart), title != null);
        }

        /// <summary>The size of a chart's title that says none: that of Excel, unless the workbook does not say which program wrote it (measured).</summary>
        double TitleSize => owner.Exists("/docProps/app.xml") ? 18 : UsualSize;

        /// <summary>How far a title is moved from where older versions would put it: a bit for the usual place of the later ones.</summary>
        (int X, int Y) Offset(in Layout layout, string text, in ChartFont font, bool isChart)
        {
            const int BitLeft = -8, BitUp = -30;
            if (!isChart)
                return default;
            if (layout is not { ModeX: 2, ModeY: 2 })
                return (BitLeft, BitUp);
            // About as wide as its letters are.
            const double Letter = 0.55, EdgeX = 18, EdgeY = 121;
            var wide = Math.Min(Whole, text.Length * Letter * font.Font.Size / Math.Max(1, width) * Whole);
            return ((int)Math.Clamp(layout.X * Whole - EdgeX - (Whole - wide) / 2, -Whole, Whole), (int)Math.Clamp(layout.Y * Whole - EdgeY, -Whole, Whole));
        }

        /// <summary>The records of a title or a label that is a text of its own.</summary>
        void Written(XElement? markup, in Owned owned, in ChartFont font, in Standing standing, in Layout layout, string text, List<(int At, int Font)> runs, XElement? rich, XElement? linked, XElement? look,
            (int X, int Y) offset, bool framed)
        {
            const int Label = 2, TitleSettings = 0x19, Overlay = 0x2F, UnitLink = 0xC;
            var link = owned.Link;
            var (own, stands, place, letters) = (owned, standing, layout, font);
            Letters(font, standing);
            Nest(() =>
            {
                At(2, 2, offset.X, offset.Y);
                output.Record(TextFont, letters.Number);
                var ends = RunsOf(runs, text);
                if (linked != null && FormulaOf(linked) is { } formula)
                    From(NameSource, FromCells, formula);
                else
                    From(NameSource, Typed);
                if (rich != null || linked != null)
                    Shown(text);
                FrameOf(Child(markup, "spPr"), style.None, style.None, FindsSize | FindsPlace, 0);
                Belongs(link);
                LabelPlace(place, offset, stands.Place);
                if (rich != null)
                    RichStream(rich, letters, stands, text, ends, link == 1);
                else
                    TextStream(look, letters, stands);
                if (link != UnitLink)
                    Settings(TitleSettings, s => s.Mark(Overlay, Says(markup, "overlay")));
            }, Label, own.Context, own.First, own.Second);
        }

        /// <summary>The place of a text for the versions that count from the chart's corner ([MS-XLS] 2.4.66 CrtLayout12).</summary>
        void LabelPlace(in Layout place, (int X, int Y) offset, int option)
        {
            Later(LabelLayout).I32(offset.X ^ offset.Y ^ (option == Moved ? 1 : 0)).U16(0);
            Modes(place);
        }

        void Titles()
        {
            const int ChartTitle = 1;
            var title = Child(chart, "title");
            var gone = Says(chart, "autoTitleDeleted");
            // A single series with a name is the title of a chart that has none.
            var one = plotted.Count == 1 && Child(plotted[0].Markup, "tx") != null;
            if (title != null && !gone || title != null && Child(title, "tx") != null)
                Title(title, new Owned(ChartTitle, 0), 0);
            else if (one && title == null && Said(chart, "autoTitleDeleted") is "0" or "false")
                Title(null, new Owned(ChartTitle, 0), 0);
            else if (one)
                Gone(new Owned(ChartTitle, 0), IsAutomatic | IsMade | IsGone);
        }

        /// <summary>A text that would be there and is not.</summary>
        void Gone(Owned owned, int marks)
        {
            Letters(Usual, new Standing(marks));
            Nest(() =>
            {
                At(2, 2);
                From(NameSource, Typed);
                Belongs(owned.Link, owned.First, owned.Second);
            });
        }
    }
}
