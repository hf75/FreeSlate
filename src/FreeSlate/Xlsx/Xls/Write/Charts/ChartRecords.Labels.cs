using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // The labels of points and of trend lines, texts at the end of the chart that name what they belong to.
    sealed partial class ChartRecords
    {
        /// <summary>What a label can show, by the bits of [MS-XLS] 2.4.76 DataLabExtContents.</summary>
        const int NameShown = 1, CategoryShown = 2, ValueShown = 4, PercentShown = 8, SizeShown = 0x10, KeyShown = 0x100;

        const int PointLink = 4, LabelContext = 5, AllPoints = 0xFFFF;

        /// <summary>The labels of a series: its own, or those of its kind.</summary>
        static XElement? LabelsOf(Serie one) => Child(one.Markup, "dLbls") ?? Child(one.Group.Markup, "dLbls");

        /// <summary>
        /// What labels show. What they do not say they show as well, but in the files of older versions: one that says no to
        /// all but the size of bubbles, as other programs write it, shows its value in Excel.
        /// </summary>
        int Shows(XElement? labels, Group group)
        {
            if (labels == null || Says(labels, "delete"))
                return 0;
            var shows = 0;
            foreach (var (name, shown) in ((string, int)[])[("showSerName", NameShown), ("showCatName", CategoryShown), ("showVal", ValueShown), ("showPercent", PercentShown), ("showBubbleSize", SizeShown), ("showLegendKey", KeyShown)])
                shows |= Says(labels, name, Unsaid) ? shown : 0;
            // Only slices have a share of the whole, and the size of what is no bubble is its value.
            if (!group.IsPie)
                shows &= ~PercentShown;
            return group.Kind == "bubble" || (shows & SizeShown) == 0 ? shows : shows & ~SizeShown | ValueShown;
        }

        /// <summary>What the labels of a series show, for the oldest versions ([MS-XLS] 2.4.11 AttachedLabel).</summary>
        int ShownBy(XElement? labels, Group group)
        {
            const int Value = 1, Percent = 2, Both = 4, Category = 0x10, Size = 0x20, Name = 0x40;
            var shows = Shows(labels, group);
            // An area shows the name of its series as if it were a category.
            var named = (shows & NameShown) != 0 ? group.Kind == "area" ? Category : Name : 0;
            var category = (shows & CategoryShown) != 0;
            return ((shows & ValueShown) != 0 ? Value : 0) | ((shows & PercentShown) != 0 ? category ? Percent | Both : Percent : 0) | (category ? Category : 0) | ((shows & SizeShown) != 0 ? Size : 0) | named;
        }

        /// <summary>The same for the text of a label, which can say one thing only: a share before a value, a value before a name.</summary>
        /// <param name="separated">Whether the label says what stands between a category and its share.</param>
        static int MarksOf(int shows, bool separated)
        {
            var key = (shows & KeyShown) != 0 ? ShowsKey : 0;
            if ((shows & PercentShown) != 0)
                return key | ((shows & (ValueShown | CategoryShown)) != CategoryShown ? ShowsPercent : separated ? ShowsBoth : ShowsBoth | ShowsPercent | ShowsCategory);
            if ((shows & ValueShown) != 0)
                return key | ShowsValue;
            return key | ((shows & (CategoryShown | NameShown)) != 0 ? ShowsCategory : 0) | ((shows & SizeShown) != 0 ? ShowsSize : 0);
        }

        /// <summary>The place of a label at its point, by the numbers of [MS-XLS] 2.4.324 Text.</summary>
        static int PlaceOf(XElement? label) => Said(label, "dLblPos") switch
        {
            "outEnd" => 1, "inEnd" => 2, "ctr" => 3, "inBase" => 4, "t" => 5, "b" => 6, "l" => 7, "r" => 8, "bestFit" => 9, _ => UsualPlace,
        };

        void Labels()
        {
            foreach (var one in plotted)
            {
                if (LabelsOf(one) is not { } labels)
                    continue;
                var singles = Children(labels, "dLbl").Where(l => Count(l, "idx", 0, 32_000) != null).DistinctBy(l => Count(l, "idx")).OrderBy(l => Count(l, "idx")).ToList();
                foreach (var single in singles)
                    Label(one, labels, single, Count(single, "idx")!.Value);
                if (Says(Child(one.Markup, "dLbls"), "delete"))
                    Gone(new Owned(PointLink, LabelContext, one.Position, AllPoints), DeletedLabel);
                else if (singles.Count > 0 || Shows(labels, one.Group) != 0)
                    Label(one, labels, null, AllPoints);
            }
            foreach (var one in series)
            {
                if (one is { Parent: not null, Bar: 0 } && Said(one.Markup, "trendlineType") != "movingAvg" && (Says(one.Markup, "dispEq", Unsaid) || Says(one.Markup, "dispRSqr", Unsaid)))
                    TrendLabel(one);
            }
        }

        /// <summary>The marks of a label that was taken away.</summary>
        const int DeletedLabel = 1 | IsAutomatic | IsGone | 0x80;

        /// <summary>The label of a point, or of all of a series.</summary>
        /// <param name="labels">The labels of the series, whose looks those of single points have that say none.</param>
        void Label(Serie one, XElement labels, XElement? single, int point)
        {
            var owned = new Owned(PointLink, LabelContext, point, one.Position);
            if (single != null && Says(single, "delete"))
            {
                Gone(new Owned(PointLink, LabelContext, one.Position, point), DeletedLabel);
                return;
            }
            var from = single ?? labels;
            var shows = Shows(from, one.Group);
            var rich = Child(Child(from, "tx"), "rich");
            var linked = Child(Child(from, "tx"), "strRef");
            var look = Child(from, "txPr") ?? Child(labels, "txPr") ?? (single != null ? Insets : null);
            var over = single != null ? FontOf(Child(labels, "txPr"), Usual.Font) : Usual;
            // The shapes of labels came with Excel 2013: those that have the usual one, clear and without a line, do not say so.
            var shape = Child(from, "spPr") ?? Child(labels, "spPr") ?? (Child(single, "txPr") != null ? new XElement(A + "spPr") : null);
            if (HasNoLooks(shape))
                shape = null;
            var separator = Child(from, "separator")?.Value.ReplaceLineEndings("\n");
            var layout = LayoutOf(from);
            var moved = layout.ModeX != 0 || layout.ModeY != 0;
            var turn = Turned(Child(rich ?? look, "bodyPr"), 0);
            var (along, across) = Lies(rich ?? look, false);
            var typed = rich != null || linked != null;
            var standing = new Standing(typed ? ShowsCategory : IsAutomatic | MarksOf(shows, separator != null), along, across, turn, moved ? Moved : PlaceOf(from));
            // How far it is from where it would be, in thousandths of the axes; slices are counted otherwise.
            var offset = moved && !one.Group.IsPie ? ((int)Math.Round(layout.X * 1000), (int)Math.Round(layout.Y * 1000)) : default;
            var format = Child(from, "numFmt") ?? Child(labels, "numFmt");
            var own = format != null && !Flag(format, "sourceLinked") && BookWriter.Text(format, "formatCode") is { Length: > 0 } code ? owner.styles.NumberFormat(code) : (int?)null;
            string text = "";
            List<(int At, int Font)> runs = [];
            var font = FontOf(look, over.Font);
            if (rich != null)
            {
                (text, runs, var first) = Read(rich, over.Font);
                font = runs.Count > 1 ? over : first;
                rich = Filled(rich, look);
            }
            else if (linked != null)
                text = CacheOf(linked).FirstOrDefault().Text ?? "";
            // More than one thing is said beside, but for a category and its share, which have words of their own.
            var contents = shows & ~KeyShown;
            var several = !typed && System.Numerics.BitOperations.PopCount((uint)contents) > 1 && (contents != (CategoryShown | PercentShown) || separator != null);
            // A label of Excel 2007 that says nothing of its text has no markup for it.
            var silent = IsFirst && rich == null && single != null && Child(single, "txPr") == null;
            LabelText(shape, owned, font, standing, layout, text, runs, rich, linked, look, offset, own, several ? contents : 0, separator, silent);
        }

        /// <summary>A typed label with what it leaves to the labels of its series: how the text lies in its shape, and what its paragraphs begin with.</summary>
        static XElement Filled(XElement rich, XElement? look)
        {
            var filled = new XElement(rich);
            if (Child(look, "bodyPr") is { } place && Child(filled, "bodyPr") is { HasAttributes: false, HasElements: false } empty)
                empty.ReplaceWith(new XElement(place));
            if (Child(Child(look, "p"), "pPr") is { } usual)
            {
                foreach (var paragraph in Children(filled, "p").Where(p => Child(p, "pPr") == null).ToList())
                    paragraph.AddFirst(new XElement(usual));
            }
            return filled;
        }

        /// <summary>What Excel says of the text of a single label that says nothing itself.</summary>
        static readonly XElement Insets = new(A + "txPr",
            new XElement(A + "bodyPr", new XAttribute("wrap", "square"), new XAttribute("lIns", 38100), new XAttribute("tIns", 19050), new XAttribute("rIns", 38100), new XAttribute("bIns", 19050), new XAttribute("anchor", "ctr"), new XElement(A + "spAutoFit")),
            new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XElement(A + "defRPr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));

        /// <param name="shape">The looks of the label's frame; null for a label without one.</param>
        /// <param name="contents">What it shows, where that is more than its marks can say.</param>
        /// <param name="silent">Whether the text has no markup.</param>
        void LabelText(XElement? shape, Owned owned, ChartFont font, Standing standing, Layout layout, string text, List<(int At, int Font)> runs, XElement? rich, XElement? linked, XElement? look,
            (int X, int Y) offset, int? format, int contents, string? separator, bool silent = false)
        {
            const int Block = 2;
            Letters(font, standing);
            Nest(() =>
            {
                At(2, 2, offset.X, offset.Y);
                output.Record(TextFont, font.Number);
                var ends = RunsOf(runs, text);
                if (linked != null && FormulaOf(linked) is { } formula)
                    From(NameSource, FromCells, formula);
                else
                    From(NameSource, Typed, null, format ?? 0, format != null);
                if (rich != null || linked != null)
                    Shown(text);
                if (shape != null)
                    FrameOf(shape, style.None, style.None, FindsSize | FindsPlace, 0);
                output.Begin(ObjectLink).U16(owned.Link).U16(owned.Second).U16(owned.First).End();
                if (contents != 0)
                {
                    var record = Later(LabelContents).U16(contents);
                    var between = SheetRecords.Cut(separator ?? "", 255);
                    record.U16(between.Length);
                    if (between.Length > 0)
                        record.U8(1).Characters(between, true);
                    record.End();
                }
                if (standing.Place == Moved)
                    LabelPlace(layout, offset, standing.Place);
                if (rich != null)
                    RichStream(rich, font, standing, text, ends, false);
                else if (!silent)
                    TextStream(look, font, standing);
            }, Block, owned.Context, owned.First, owned.Second);
        }

        /// <summary>Writes where the fonts of a text begin, if there are several; gives them with the end of the text.</summary>
        List<(int At, int Font)> RunsOf(List<(int At, int Font)> runs, string text)
        {
            if (runs.Count <= 1)
                return [];
            List<(int At, int Font)> ends = [.. runs, (text.Length, 0)];
            output.Begin(TextRuns).U16(ends.Count);
            foreach (var (at, number) in ends)
                output.U16(at).U16(number);
            output.End();
            return ends;
        }

        /// <summary>The equation of a trend line and how good it is.</summary>
        void TrendLabel(Serie one)
        {
            var label = Child(one.Markup, "trendlineLbl");
            var rich = Child(Child(label, "tx"), "rich");
            var look = Child(label, "txPr");
            var layout = LayoutOf(label);
            var moved = layout.ModeX != 0 || layout.ModeY != 0;
            var turn = Turned(Child(rich ?? look, "bodyPr"), 0);
            var standing = new Standing(ShowsCategory | (rich == null ? IsAutomatic : 0), 2, 2, turn, moved ? Moved : UsualPlace);
            var (text, runs, font) = rich != null ? Read(rich, Usual.Font) : ("", [], FontOf(look, Usual.Font));
            var format = Child(label, "numFmt");
            var number = BookWriter.Text(format, "formatCode") is { Length: > 0 } code ? owner.styles.NumberFormat(code) : 0;
            var offset = moved ? ((int)Math.Round(layout.X * 1000), (int)Math.Round(layout.Y * 1000)) : default;
            LabelText(Child(label, "spPr"), new Owned(PointLink, LabelContext, AllPoints, one.Position), runs.Count > 1 ? Usual : font, standing, layout, text, runs, rich, null, look, offset,
                number, 0, null);
        }
    }
}
