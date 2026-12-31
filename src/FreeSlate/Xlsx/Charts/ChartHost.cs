using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Charts
{

    /// <summary>
    /// What a workbook is told that works on a chart of a slide (see Pptx.ChartDesk): the chart takes the colors and the fonts of the slide's theme,
    /// not of the workbook's, and its letters are larger.
    /// </summary>
    /// <param name="colors">The colors, fonts and lists of looks of the slide.</param>
    /// <param name="seen">What a color of the theme is on the slide.</param>
    sealed class ChartHost(ColorContext colors, Func<StyleColor, uint?> seen)
    {
        /// <summary>How much larger the letters of PowerPoint's charts are than those of Excel's, in the parts of their styles as in new pieces (measured: 11.97 points for 9, 13.3 for 10, 18.62 for 14, 19.15 for 14.4).</summary>
        const double Letters = 1.33;

        public ColorContext Colors { get; } = colors;

        public uint? Seen(StyleColor color) => seen(color);

        /// <summary>Whether the chart is only read: a change would not come to the presentation.</summary>
        public bool IsRead { get; set; }

        /// <summary>Refuses to change a chart that is only read.</summary>
        /// <exception cref="InvalidOperationException">It is.</exception>
        public void Check()
        {
            if (IsRead)
                throw new InvalidOperationException("The chart of a slide is changed within SlideShape.ChangeChart: SlideShape.Chart is a copy to read from.");
        }

        /// <summary>Gives the letters of markup made for a sheet the sizes they have on slides; without a host it stays as it is.</summary>
        public static XElement Sized(ChartHost? host, XElement made)
        {
            if (host == null)
                return made;
            foreach (var size in made.DescendantsAndSelf().Where(e => e.Name.LocalName is "defRPr" or "rPr" or "endParaRPr").Select(e => e.Attribute("sz")).OfType<XAttribute>())
            {
                if (double.TryParse(size.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var points))
                    size.Value = Math.Round(points * Letters).ToString(CultureInfo.InvariantCulture);
            }
            return made;
        }

        /// <summary>The part of a style for a chart on a slide: its letters larger, and said of the whole chart what it may leave out.</summary>
        public static string Part(ChartHost? host, string part, int style)
        {
            if (host == null)
                return part;
            var made = Sized(host, XElement.Parse(part, LoadOptions.PreserveWhitespace));
            if (made.Elements().FirstOrDefault(e => e.Name.LocalName == "chartArea") is { } area && LookTable.Shape("chartArea", style) is { } look && Leaves(look, style) is var (fill, line) && line)
                area.SetAttributeValue("mods", fill ? "allowNoFillOverride allowNoLineOverride" : "allowNoLineOverride");
            return made.ToString(SaveOptions.DisableFormatting);
        }

        /// <summary>
        /// Whether a style lets a chart go without the fill and the line about it, as charts on slides do then (measured with forty styles: those of a plain light ground let both go, 230 and 246 the line
        /// alone; those with a darker line, dark, shaded and hatched ones keep theirs).
        /// </summary>
        static (bool Fill, bool Line) Leaves(string look, int style)
        {
            var plain = look.StartsWith("bg1 ", StringComparison.Ordinal) || look.StartsWith("lt1 ln(0.75 tx1", StringComparison.Ordinal);
            return (plain, plain || style is 230 or 246);
        }

        /// <summary>Leaves out the fill and the line about the whole chart where its style lets a chart do so, for it stands on a slide's ground.</summary>
        /// <param name="shape">The look of the area (c:spPr), which is changed.</param>
        /// <param name="look">What the style says of it.</param>
        /// <param name="style">The number of the style.</param>
        public static void Clear(XElement shape, string look, int style)
        {
            var (fill, border) = Leaves(look, style);
            if (fill)
                shape.Elements().Where(e => e.Name.LocalName is "solidFill").ToList().ForEach(f => f.ReplaceWith(new XElement(f.Name.Namespace + "noFill")));
            if (border && shape.Element(Ns.A + "ln") is { } line)
                line.ReplaceWith(new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")));
        }
    }
}

namespace FreeSlate.Xlsx
{
    public sealed partial class Chart
    {
        /// <summary>Begins a new chart of a slide as PowerPoint does: its letters as large as they are there, without a fill, a line or a title; the name of an only series still stands above (measured, AddChart2).</summary>
        internal void Begin()
        {
            if (Extended)
            {
                Title = null;
                return;
            }
            Change(() =>
            {
                ChartHost.Sized(Sheet.Workbook.Host, Root);
                Body.Elements(ChartXml.C + "title").Remove();
                ChartXml.Set(Body, "autoTitleDeleted", false, ChartXml.Body);
                if (Root.Element(ChartXml.C + "spPr") is { } area && LookTable.Shape("chartArea", LookTable.Usual(Kind)) is { } look)
                    ChartHost.Clear(area, look, LookTable.Usual(Kind));
            });
        }

        /// <summary>Empties the cells the chart shows, and takes the table about them away; gives the row and the column they began at.</summary>
        internal (int Row, int Column) Emptied()
        {
            var areas = Root.Descendants().Where(e => e.Name.LocalName == "f").Select(f => ExtendedNames.Resolve(Sheet.Workbook, f.Value)).OfType<string>()
                .SelectMany(f => ChartValues.Split(f.Trim('(', ')'))).Select(p => ChartSource.Cells(Sheet, p)).OfType<(Worksheet Sheet, RangeRef Range)>().Where(p => p.Sheet == Sheet).Select(p => p.Range).Distinct().ToList();
            if (areas.Count == 0)
                return (0, 0);
            var whole = new RangeRef(areas.Min(a => a.Row), areas.Min(a => a.Column), areas.Max(a => a.LastRow), areas.Max(a => a.LastColumn));
            foreach (var table in Sheet.Workbook.Tables.Where(t => t.Sheet == Sheet && t.Range.Row <= whole.LastRow && t.Range.LastRow >= whole.Row && t.Range.Column <= whole.LastColumn && t.Range.LastColumn >= whole.Column).ToList())
                table.ConvertToRange();
            Sheet.ClearCells(whole, CellClear.Contents);
            return (whole.Row, whole.Column);
        }
    }
}
