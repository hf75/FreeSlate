using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ChartWriter
    {
        /// <summary>What labels show.</summary>
        readonly record struct Shows(bool Key, bool Value, bool Category, bool Series, bool Percent, bool Size)
        {
            public bool Any => Key || Value || Category || Series || Percent || Size;
        }

        static IEnumerable<XElement> Markup(Shows shows) =>
        [
            Value("showLegendKey", shows.Key), Value("showVal", shows.Value), Value("showCatName", shows.Category), Value("showSerName", shows.Series), Value("showPercent", shows.Percent), Value("showBubbleSize", shows.Size),
        ];

        /// <summary>What an AttachedLabel record says is shown.</summary>
        static Shows Attached(ChartNode? label) => label == null ? default : new(false, label.Bit(0, 0), label.Bit(0, 4) || label.Bit(0, 2), label.Bit(0, 6), label.Bit(0, 1) || label.Bit(0, 2), label.Bit(0, 5));

        /// <summary>What a text says it shows of its point; a newer version says it in a record of its own.</summary>
        static Shows Told(ChartNode text)
        {
            if (text.First(ChartNode.DataLabExtContents) is { } newer)
                return new(text.Bit(24, 1), newer.Bit(12, 2), newer.Bit(12, 1), newer.Bit(12, 0), newer.Bit(12, 3), newer.Bit(12, 4));
            var both = text.Bit(24, 11);
            return new(text.Bit(24, 1), text.Bit(24, 2), text.Bit(24, 14) || both, false, text.Bit(24, 12) || both, text.Bit(24, 13));
        }

        /// <summary>What the labels of all series of a group show that say nothing themselves.</summary>
        /// <param name="told">Whether a series says something itself.</param>
        XElement GroupLabels(Group group, bool told)
        {
            var result = new XElement(C + "dLbls");
            var shows = Attached(group.Node.First(ChartNode.DataFormat)?.First(ChartNode.AttachedLabel));
            result.Add(Markup(shows));
            if (group.Node.First(ChartNode.DataLabExtContents) is { } newer && Separator(newer) is { Length: > 0 } between)
                result.Add(new XElement(C + "separator", between));
            // Lines to the labels are shown where no series says otherwise (measured).
            if (group.Kind.Type is ChartNode.Pie or ChartNode.BopPop)
                result.Add(Value("showLeaderLines", group.Series.Count > 0 && (!told || Leading(group))));
            return result;
        }

        /// <summary>Whether lines lead from slices to their labels: never in a ring, always where some slices stand in a second pie.</summary>
        static bool Leading(Group group) => group.Kind.Type == ChartNode.BopPop || group.Kind.Type == ChartNode.Pie && group.Kind.U16(2) == 0 && group.Kind.Bit(4, 1);

        /// <summary>The labels of a series: those of single points, then what all of them show; null where the series says nothing.</summary>
        XElement? Labels(Row line, Group group)
        {
            var own = chart.All(ChartNode.Text).Where(t => t.First(ChartNode.ObjectLink) is { } link && link.U16(0) == 4 && link.U16(2) == line.Index).ToList();
            var whole = own.Find(t => t.First(ChartNode.ObjectLink)!.U16(4) == 0xFFFF);
            var points = own.Where(t => t.First(ChartNode.ObjectLink)!.U16(4) != 0xFFFF).OrderBy(t => t.First(ChartNode.ObjectLink)!.U16(4)).ToList();
            var attached = line.Format?.First(ChartNode.AttachedLabel);
            if (whole == null && points.Count == 0 && attached == null)
                return null;
            var result = new XElement(C + "dLbls");
            foreach (var text in points)
            {
                var label = new XElement(C + "dLbl", Value("idx", text.First(ChartNode.ObjectLink)!.U16(4)));
                if (text.Bit(24, 6))
                    label.Add(Value("delete", true));
                else
                {
                    label.Add(Layout(text));
                    if (!text.Bit(24, 4))
                        label.Add(Words(text, Turn(text)));
                    label.Add(LabelLook(text, group, whole, false));
                }
                result.Add(label);
            }
            if (whole != null && whole.Bit(24, 6) && points.Count == 0)
            {
                result.Add(Value("delete", true));
                return result;
            }
            if (whole != null)
                result.Add(LabelLook(whole, group, null, true));
            else
                result.Add(Markup(Attached(attached)));
            result.Add(Value("showLeaderLines", Leading(group)));
            if (Leading(group))
                result.Add(GroupLine(group, 3, "leaderLines"));
            return result;
        }

        static readonly string?[] places = [null, "outEnd", "inEnd", "ctr", "inBase", "t", "b", "l", "r", "bestFit", null];

        static string? UsualPlace(Group group) => group.Kind.Type switch
        {
            ChartNode.Bar when group.Solid == null => group.Kind.Bit(4, 1) || group.Kind.Bit(4, 2) ? "ctr" : "outEnd",
            ChartNode.Line when group.Solid == null => "r",
            ChartNode.Scatter => "r",
            ChartNode.Pie when group.Kind.U16(2) == 0 => "bestFit",
            ChartNode.BopPop => "bestFit",
            _ => null,
        };

        /// <param name="whole">What says how all labels of the series look.</param>
        /// <param name="all">Whether it is that of all labels of a series.</param>
        IEnumerable<object?> LabelLook(ChartNode text, Group group, ChartNode? whole, bool all)
        {
            var brai = text.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 0);
            if (brai != null && brai.Bit(2, 0))
                yield return new XElement(C + "numFmt", new XAttribute("formatCode", FormatCode(brai.U16(4))), new XAttribute("sourceLinked", "0"));
            var (box, look) = (TextGround(text), TextLook(text, text, Turn(text)));
            // A label whose look a newer version gave, and that looks as all of its series do, does not say so once more (measured).
            if (whole != null && text.First(ChartNode.TextPropsStream) is { } given && given.I32(16) > 0 && XNode.DeepEquals(box, TextGround(whole)) && XNode.DeepEquals(look, TextLook(whole, whole, Turn(whole))))
                (box, look) = (null, null);
            yield return box;
            // The labels of a whole series are boxes as large as their text, with room around it (measured).
            if (all && TextStream(text, text, text.First(ChartNode.FontX)) == null && look?.Element(A + "bodyPr") is { } body)
            {
                body.Add(new XAttribute("wrap", "square"), new XAttribute("lIns", "38100"), new XAttribute("tIns", "19050"), new XAttribute("rIns", "38100"), new XAttribute("bIns", "19050"), new XAttribute("anchor", "ctr"),
                    new XElement(A + "spAutoFit"));
            }
            yield return look;
            // Files before Excel 97 do not say it: outside, which goes without saying but for slices (measured).
            var place = Older && group.Kind.Type == ChartNode.Pie && group.Kind.U16(2) == 0 ? 1 : Math.Min(text.U16(28) & 15, places.Length - 1);
            // One that was moved is said to stand where the labels of its kind stand by themselves (measured with columns, stacks and slices).
            if ((place == 10 ? UsualPlace(group) : places[place]) is { } said && (!all || said != "ctr" || group.Kind.Type != ChartNode.Bar))
                yield return Value("dLblPos", said);
            foreach (var part in Markup(text.Bit(24, 6) ? default : Told(text)))
                yield return part;
            if (text.First(ChartNode.DataLabExtContents) is { } newer && Separator(newer) is { Length: > 0 } between)
                yield return new XElement(C + "separator", between);
        }

        /// <summary>How a label is turned; null for one that stands as usual.</summary>
        static int? Turn(ChartNode text) => Turned(text) is not 0 and var turned ? turned : null;

        static string? Separator(ChartNode contents)
        {
            try
            {
                return contents.Data.Length > 14 ? Printable(BiffRecord.Over(contents.Data, 14, contents.Data.Length - 14).XLUnicodeString()) : null;
            }
            catch (InvalidDataException)
            {
                return null;
            }
        }

        /// <summary>The entries of the legend that were taken away or that look otherwise.</summary>
        IEnumerable<XElement> LegendEntries()
        {
            var at = 0;
            foreach (var series in chart.All(ChartNode.Series))
            {
                foreach (var exception in series.All(ChartNode.LegendException))
                {
                    if (exception.Bit(2, 0))
                        yield return new XElement(C + "legendEntry", Value("idx", exception.U16(0) == 0xFFFF ? at : exception.U16(0)), Value("delete", true));
                    else if (exception.First(ChartNode.Text) is { } text)
                        yield return new XElement(C + "legendEntry", Value("idx", exception.U16(0) == 0xFFFF ? at : exception.U16(0)), TextLook(text, exception, null, legend: true));
                }
                at++;
            }
        }
    }
}
