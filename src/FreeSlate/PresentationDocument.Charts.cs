using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

/// <summary>Charts on slides (catalog: chart.*): each with a workbook of its own in the presentation, whose cells its numbers are. What changes them is what changes the charts on sheets (see Pptx.ChartDesk).</summary>
public sealed partial class PresentationDocument
{
    /// <summary>The charts read last, with the bytes of their parts then.</summary>
    readonly Dictionary<string, (byte[] Part, byte[]? Book, Chart Read)> readCharts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Puts a chart on a slide: deck.AddChart(slide, ChartKind.Column, new object?[,] { { null, "2025", "2026" }, { "North", 12, 14 }, { "South", 9, 11 } }).
    /// Its numbers stand in a workbook of its own in the presentation, which PowerPoint opens for "Edit Data". Like PowerPoint's own it begins without a fill, a border or a title.
    /// </summary>
    /// <param name="slide">The slide (<see cref="DeckSlide"/> or its id).</param>
    /// <param name="kind">The kind of chart.</param>
    /// <param name="data">
    /// The cells, row by row, with the names of the rows and columns as the kind wants them: texts, numbers, truth values, dates (<see cref="DateTime"/>, <see cref="DateOnly"/>), null for an empty cell.
    /// Points have their x values in the first column, bubbles their sizes in every third.
    /// </param>
    /// <param name="left">Its place in points; without one it stands in the middle, as PowerPoint puts new charts.</param>
    /// <param name="top">Its place from the top.</param>
    /// <param name="width">Its width in points; two thirds of the slide's without one.</param>
    /// <param name="height">Its height in points; two thirds of the width without one.</param>
    /// <param name="seriesInRows">Whether each row is a series, or each column; null for what Excel makes of the cells: the longer side has the points.</param>
    /// <exception cref="InvalidOperationException">The kind cannot be made of the cells: a stock chart shows a fixed number of prices, a surface lies between two series or more.</exception>
    public SlideShape AddChart(uint slide, ChartKind kind, object?[,] data, double? left = null, double? top = null, double? width = null, double? height = null, bool? seriesInRows = null)
    {
        Charted(kind, data);
        var (across, down) = (context.SlideWidth / Units.EmuPerPoint, context.SlideHeight / Units.EmuPerPoint);
        var wide = width ?? across * 2 / 3;
        var high = height ?? Math.Min(wide * 2 / 3, down);
        var box = Box(left ?? (across - wide) / 2, top ?? (down - high) / 2, wide, high);
        return Added(slide, "Chart", (edit, id, name) =>
        {
            var desk = NewChart(slide, kind, data, seriesInRows, box.Width / Units.EmuPerPoint, box.Height / Units.EmuPerPoint);
            return ChartFrame(edit, PartOf(slide), desk, desk.Store(edit, null), id, name, box, new XElement(Ns.P + "nvPr"));
        });
    }

    internal static void Charted(ChartKind kind, object?[,] data)
    {
        ArgumentNullException.ThrowIfNull(data);
        if (kind is < ChartKind.Column or >= ChartKind.Other)
            throw new ArgumentOutOfRangeException(nameof(kind), kind, "A new chart is of a kind the list names.");
        if (data.Length == 0)
            throw new ArgumentException("A chart shows some cells.", nameof(data));
    }

    internal ChartHost HostOf(uint slide) => new(At(slide).Colors, new SlideHome(this, slide).Seen);

    /// <summary>A new chart on its desk, as PowerPoint begins one.</summary>
    internal ChartDesk NewChart(uint slide, ChartKind kind, object?[,] data, bool? byRows, double width, double height)
    {
        var desk = ChartDesk.Make(kind, sheet => Filled(sheet, 0, 0, data), byRows, width, height, HostOf(slide));
        desk.Chart.Begin();
        return desk;
    }

    /// <summary>Writes values into cells and gives them the table PowerPoint's data has, where its first row names the columns; the cells as a reference.</summary>
    internal static string Filled(Worksheet sheet, int row, int column, object?[,] data)
    {
        var (rows, columns) = (data.GetLength(0), data.GetLength(1));
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var (value, date) = Cell(data[r, c]);
                if (value.IsEmpty)
                    continue;
                sheet[row + r, column + c] = value;
                if (date)
                    sheet.Format(new RangeRef(row + r, column + c, row + r, column + c), new FormatChange { NumberFormat = "m/d/yyyy" });
            }
        }
        var range = new RangeRef(row, column, row + rows - 1, column + columns - 1);
        var names = Enumerable.Range(0, columns).Select(c => data[0, c]).ToList();
        if (rows > 1 && names.Skip(1).All(n => n is string { Length: > 0 }) && names[0] is null or string && names.Skip(1).Append(names[0] ?? " ").Distinct().Count() == columns
            && !sheet.Workbook.Tables.Any(t => t.Sheet == sheet && t.Range.Row <= range.LastRow && t.Range.LastRow >= range.Row && t.Range.Column <= range.LastColumn && t.Range.LastColumn >= range.Column))
        {
            // The corner has a name as PowerPoint gives it one: a space.
            if (string.IsNullOrEmpty((string?)names[0]))
                sheet[row, column] = " ";
            sheet.AddTable(range).StyleName = null;
        }
        return range.ToString();
    }

    static (CellValue Value, bool Date) Cell(object? value) => value switch
    {
        null => (CellValue.Empty, false),
        CellValue cell => (cell, false),
        string text => (text, false),
        bool logical => (logical, false),
        DateTime date => (date.ToOADate(), true),
        DateOnly day => (day.ToDateTime(TimeOnly.MinValue).ToOADate(), true),
        double or float or decimal or int or long or short or byte or sbyte or uint or ulong or ushort => (Convert.ToDouble(value, CultureInfo.InvariantCulture), false),
        _ => throw new ArgumentException($"A cell holds a text, a number, a truth value, a date or nothing, no {value.GetType().Name}.", nameof(value)),
    };

    /// <summary>The frame of a chart on a slide. One of the kinds Office 2016 brought stands beside a shape for programs that do not know them, as PowerPoint writes it.</summary>
    internal static XElement ChartFrame(Edit edit, string slide, ChartDesk desk, string part, uint id, string name, (long X, long Y, long Width, long Height) box, XElement application)
    {
        var relationship = edit.Relate(slide, desk.IsExtended ? ExtendedMarkup.RelationshipType : ChartMarkup.PartType, part);
        XNamespace chart = desk.IsExtended ? ExtendedXml.Namespace : ChartMarkup.C;
        var frame = Frame(id, name, box, application, new XElement(chart + "chart", new XAttribute(XNamespace.Xmlns + (desk.IsExtended ? "cx" : "c"), chart.NamespaceName), new XAttribute(Ns.R + "id", relationship)), chart.NamespaceName);
        if (Placeholders.Ph(frame) == null)
            frame.Descendants(Ns.A + "graphicFrameLocks").Remove();
        return desk.IsExtended ? Alternative(frame, desk.Kind) : frame;
    }

    /// <summary>A frame only newer programs know, and for the others a box in its place that says so.</summary>
    static XElement Alternative(XElement frame, ChartKind kind)
    {
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var (prefix, version) = ExtendedMarkup.Needs(kind);
        var (named, place) = (frame.Descendants(Ns.P + "cNvPr").First(), frame.Element(Ns.P + "xfrm")!);
        var instead = new XElement(Ns.P + "sp",
            new XElement(Ns.P + "nvSpPr", new XElement(Ns.P + "cNvPr", named.Attribute("id"), named.Attribute("name")), new XElement(Ns.P + "cNvSpPr", new XElement(Ns.A + "spLocks", new XAttribute("noTextEdit", 1))), new XElement(Ns.P + "nvPr")),
            new XElement(Ns.P + "spPr", new XElement(Ns.A + "xfrm", place.Elements()), new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")),
                new XElement(Ns.A + "solidFill", new XElement(Ns.A + "prstClr", new XAttribute("val", "white"))), new XElement(Ns.A + "ln", new XAttribute("w", 9525), new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", "A6A6A6"))))),
            new XElement(Ns.P + "txBody", new XElement(Ns.A + "bodyPr", new XAttribute("vertOverflow", "clip"), new XAttribute("horzOverflow", "clip")), new XElement(Ns.A + "lstStyle"),
                new XElement(Ns.A + "p", new XElement(Ns.A + "r", new XElement(Ns.A + "rPr", new XAttribute("lang", "en-US"), new XAttribute("sz", 1100)),
                    new XElement(Ns.A + "t", "A chart of a kind this program does not know. PowerPoint shows it from version 2016 on.")))));
        return new XElement(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName),
            new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + prefix, version), new XAttribute("Requires", prefix), frame), new XElement(mc + "Fallback", instead));
    }

    /// <summary>Whether another part than a chart's names a workbook too.</summary>
    internal bool IsShared(Edit edit, string workbook, string chart) => package.PartNames.Any(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && !p.Equals(chart, StringComparison.OrdinalIgnoreCase)
        && edit.Exists(p) && edit.Relationships(p).Any(r => !r.External && r.Target.Equals(workbook, StringComparison.OrdinalIgnoreCase)));

    /// <summary>A chart as it is now, to read from.</summary>
    internal Chart ReadChart(uint slide, string part, string? workbook, double width, double height)
    {
        var fresh = edit == null;
        byte[]? Bytes(string? name) => name != null && package.Exists(name) ? package.ReadBytes(name, keep: true) : null;
        var (chart, book) = fresh ? (Bytes(part), Bytes(workbook)) : (null, null);
        if (chart != null && readCharts.TryGetValue(part, out var known) && known.Part == chart && known.Book == book)
            return known.Read;
        var host = HostOf(slide);
        var read = Edited(e => ChartDesk.Open(e, part, width, height, host)).Chart;
        host.IsRead = true;
        if (chart != null)
        {
            if (readCharts.Count >= 32)
                readCharts.Clear();
            readCharts[part] = (chart, book, read);
        }
        return read;
    }
}

// Charts among the objects of a slide.
public sealed partial class SlideShape
{
    /// <summary>The part of the chart the object is, and of its workbook; null for anything else.</summary>
    (string Part, string? Workbook)? ChartParts
    {
        get
        {
            var id = (string?)Element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Elements().FirstOrDefault(e => e.Name == Ns.C + "chart" || e.Name == ExtendedXml.Cx + "chart")?.Attribute(Ns.R + "id");
            return deck.Edited(edit => edit.Relationship(deck.PartOf(Slide), id) is { External: false } link && edit.Exists(link.Target)
                ? (link.Target, edit.Relationships(link.Target).FirstOrDefault(r => r is { External: false } && r.Is("package"))?.Target) : ((string, string?)?)null);
        }
    }

    /// <summary>
    /// The chart the object is, as it is now; null for anything else. It is there to be read, with the cells of its numbers on its <see cref="Chart.Sheet"/>: changes are made within <see cref="ChangeChart"/>, and
    /// asked of this one they are refused. After a change ask for it anew.
    /// </summary>
    public Chart? Chart => Kind == SlideShapeKind.Chart && ChartParts is var (part, workbook) ? deck.ReadChart(Slide, part, workbook, Width, Height) : null;

    /// <summary>
    /// Changes the chart, as one change of the presentation: shape.ChangeChart(chart => { chart.Title = "Sales"; chart.Legend = LegendPosition.Right; chart.Sheet["B2"] = 14; }). The chart is the one of
    /// workbooks, with all its members, and its cells are those of the workbook PowerPoint opens for "Edit Data"; what the chart shows of them follows. The place, the size and the name are the shape's.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object is no chart; or what is asked for is something Office refuses.</exception>
    public void ChangeChart(Action<Chart> change)
    {
        ArgumentNullException.ThrowIfNull(change);
        Change(() =>
        {
            if (Kind != SlideShapeKind.Chart || ChartParts is not var (part, _))
                throw new InvalidOperationException("The object is no chart.");
            deck.Edited(edit =>
            {
                var desk = ChartDesk.Open(edit, part, Width, Height, deck.HostOf(Slide));
                change(desk.Chart);
                var now = desk.Store(edit, part);
                if (now != part)
                    Reframe(edit, desk, now);
            });
        });
    }

    /// <summary>Gives the chart other numbers: the cells it showed are emptied, and the new ones stand where they stood. Series the chart had keep their looks.</summary>
    /// <param name="data">The cells with the names of the rows and columns (see <see cref="PresentationDocument.AddChart"/>).</param>
    /// <param name="seriesInRows">Whether each row is a series, or each column; null for what Excel makes of the cells.</param>
    /// <exception cref="InvalidOperationException">The object is no chart; or its kind cannot be made of the cells.</exception>
    public void SetChartData(object?[,] data, bool? seriesInRows = null)
    {
        PresentationDocument.Charted(ChartKind.Column, data);
        ChangeChart(chart =>
        {
            var sheet = chart.Sheet;
            var (row, column) = chart.Emptied();
            chart.SetData(PresentationDocument.Filled(sheet, row, column, data), seriesInRows);
        });
    }

    /// <summary>Puts a new chart into an empty placeholder for charts or for anything, as large as the place; the object is the chart from then on.</summary>
    /// <param name="kind">The kind of chart.</param>
    /// <param name="data">The cells with the names of the rows and columns (see <see cref="PresentationDocument.AddChart"/>).</param>
    /// <param name="seriesInRows">Whether each row is a series, or each column; null for what Excel makes of the cells.</param>
    /// <exception cref="InvalidOperationException">It is no empty placeholder that takes a chart; or the kind cannot be made of the cells.</exception>
    public void SetChart(ChartKind kind, object?[,] data, bool? seriesInRows = null)
    {
        PresentationDocument.Charted(kind, data);
        deck.Edited(edit =>
        {
            Vacant(PlaceholderKind.Chart, "chart");
            var desk = deck.NewChart(Slide, kind, data, seriesInRows, Width, Height);
            Reframe(edit, desk, desk.Store(edit, null));
        });
    }

    /// <summary>Has the object show a chart in a frame of its place and size, with its name and what else is said of it.</summary>
    void Reframe(PresentationDocument.Edit edit, ChartDesk desk, string part)
    {
        var (element, frame) = (Element, Frame);
        var said = element.Elements().First();
        var into = PresentationDocument.ChartFrame(edit, deck.PartOf(Slide), desk, part, Id, Name,
            ((long)Math.Round(frame.X), (long)Math.Round(frame.Y), (long)Math.Round(frame.Width), (long)Math.Round(frame.Height)), new XElement(said.Element(Ns.P + "nvPr") ?? new XElement(Ns.P + "nvPr")));
        into.DescendantsAndSelf(Ns.P + "graphicFrame").First().Descendants(Ns.P + "cNvPr").First().ReplaceWith(new XElement(Named(element)));
        PresentationDocument.Unit(element).ReplaceWith(into);
    }
}
