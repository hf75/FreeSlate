using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>What a field in the text of a label shows.</summary>
public enum LabelField
{
    /// <summary>The value of the point; of points and bubbles that on the second axis.</summary>
    Value,

    /// <summary>The name of its category, or the x value of points and bubbles.</summary>
    Category,
    Series,
    Percent,
    BubbleSize,

    /// <summary>The text of the point's cell among those the series takes labels from (<see cref="ChartSeries.LabelCells"/>).</summary>
    CellRange,

    /// <summary>The text of one cell.</summary>
    Cell,
}

// Labels beside what the values themselves say: the texts of cells, lines that lead to them, and those of single points.
public sealed partial class ChartSeries
{
    static readonly XNamespace C15 = ChartExtensions.C15;

    /// <summary>
    /// The cells whose texts the labels show, one for each point, before what else they say: Sheet1!$D$2:$D$5; null for none.
    /// A series without labels gets some that show nothing but these.
    /// </summary>
    public string? LabelCells
    {
        get => !Extended && ChartExtensions.Flag(Element.Element(C + "dLbls"), "showDataLabelsRange") ? ChartExtensions.Find(Element, "datalabelsRange")?.Element(C15 + "f")?.Value : null;
        set
        {
            chart.Classic("labels of cells");
            var formula = value == null ? null : ChartSource.Line(chart.Sheet, value);
            if (formula == null && LabelCells == null)
                return;
            chart.Change(() =>
            {
                ChartExtensions.Remove(Element, "datalabelsRange");
                if (formula == null)
                {
                    var had = Element.Element(C + "dLbls")!;
                    foreach (var one in had.Elements(C + "dLbl").Where(l => ChartExtensions.Find(l, "xForSave") != null).ToList())
                        one.Remove();
                    ChartExtensions.Remove(had, "showDataLabelsRange");
                    if (!Shown.Any(s => chart.Says(had, s)) && had.Element(C + "dLbl") == null)
                        had.Remove();
                    return;
                }
                var labels = Element.Element(C + "dLbls");
                if (labels == null || Flag(labels, "delete", false))
                {
                    labels = Label(false);
                }
                ChartExtensions.SetLabel(labels, "showDataLabelsRange", true);
                var range = ChartExtensions.Made(new XElement(C15 + "datalabelsRange", new XElement(C15 + "f", formula)));
                // It stands behind names that are put aside.
                if (ChartExtensions.List(Element).Elements(C + "ext").LastOrDefault(e => e.Elements().Any(p => p.Name == C15 + "filteredSeriesTitle" || p.Name == C15 + "filteredCategoryTitle")) is { } aside)
                    aside.AddAfterSelf(range);
                else
                    ChartExtensions.List(Element).AddFirst(range);
            }, true);
        }
    }

    /// <summary>What labels can show of a point, as the file names it.</summary>
    static readonly string[] Shown = ["showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"];

    /// <summary>Gives the series labels, made anew: of its values, or of nothing for now.</summary>
    XElement Label(bool values)
    {
        var made = chart.Made(ChartMarkup.Labels);
        if (!values)
            Set(made, "showVal", false, ChartXml.Labels);
        // Only pies had lines to their labels from the beginning: the others say of theirs in an extension.
        if (!OfPie)
            ChartExtensions.SetLabel(made, "showLeaderLines", false);
        Put(Element, made, Series);
        // The lines to labels drawn away from their slices are those of the series now.
        if (Group.Element(C + "dLbls") is { } common && common.Element(C + "showLeaderLines") != null)
            Set(common, "showLeaderLines", false, ChartXml.Labels);
        return made;
    }

    /// <summary>Labels a style puts on: they show the values for now, and lines lead to those that are moved.</summary>
    internal XElement LabelAnew()
    {
        var made = Label(true);
        made.Elements(C + "showLeaderLines").Remove();
        SetLeaders(made, true);
        return made;
    }

    /// <summary>The labels of the series for those of one point: made to show nothing, where the series has none.</summary>
    internal XElement LabelsOfPoints()
    {
        if (Element.Element(C + "dLbls") is { } had && !Flag(had, "delete", false))
            return had;
        var made = Label(false);
        made.Elements(C + "showLeaderLines").Remove();
        SetLeaders(made, true);
        return made;
    }

    bool OfPie => Group.Name.LocalName is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart";

    /// <summary>Whether a line leads from a point to a label that was moved away from it.</summary>
    public bool LeaderLines
    {
        get => !Extended && Element.Element(C + "dLbls") is { } labels && (OfPie ? chart.Says(labels, "showLeaderLines") : ChartExtensions.Flag(labels, "showLeaderLines"));
        set
        {
            chart.Classic("lines to its labels");
            var labels = Element.Element(C + "dLbls") ?? throw new InvalidOperationException("The series has no labels.");
            chart.Change(() => SetLeaders(labels, value));
        }
    }

    void SetLeaders(XElement labels, bool shown)
    {
        var look = chart.Made(ChartMarkup.Gridlines("leaderLines", 35));
        if (OfPie)
        {
            Set(labels, "showLeaderLines", shown, ChartXml.Labels);
            // What the chart says of all its series says the same.
            if (Group.Element(C + "dLbls") is { } all)
                Set(all, "showLeaderLines", shown, ChartXml.Labels);
            if (!shown)
                labels.Elements(C + "leaderLines").Remove();
            else if (labels.Element(C + "leaderLines") == null)
                Put(labels, look, ChartXml.Labels);
            return;
        }
        ChartExtensions.SetLabel(labels, "showLeaderLines", shown);
        if (!shown)
            ChartExtensions.Remove(labels, "leaderLines");
        else if (ChartExtensions.Find(labels, "leaderLines") == null)
        {
            var lines = new XElement(C15 + "leaderLines", look.Elements());
            if (look.Annotation<Charts.Looks.FreshLooks>() is { } fresh)
                lines.AddAnnotation(fresh);
            ChartExtensions.PutLabel(labels, lines);
        }
    }

    /// <summary>The look of the lines to the labels.</summary>
    public ShapeLook LeaderLineLook => new(() => Element.Element(C + "dLbls") is { } labels && (OfPie ? labels.Element(C + "leaderLines") : ChartExtensions.Find(labels, "leaderLines")) is { } lines ? lines
        : throw new InvalidOperationException("No lines lead to the labels of the series."), "spPr", c => chart.Change(c), 9525, ["spPr"]) { Home = chart.Home };

    DataLabels ReadLabels(XElement labels) => new()
    {
        Value = chart.Says(labels, "showVal"), Category = chart.Says(labels, "showCatName"), Series = chart.Says(labels, "showSerName"), Percent = chart.Says(labels, "showPercent"),
        BubbleSize = chart.Says(labels, "showBubbleSize"), LegendKey = chart.Says(labels, "showLegendKey"), Separator = labels.Element(C + "separator")?.Value,
        Position = (DataLabelPosition)Math.Max(0, Array.IndexOf(Places, Val(labels, "dLblPos"))),
        NumberFormat = labels.Element(C + "numFmt") is { } format && !Editing.SheetSections.Flag(format, "sourceLinked", false) ? (string?)format.Attribute("formatCode") : null,
    };

    static bool Says(DataLabels labels) => labels.Value || labels.Category || labels.Series || labels.Percent || labels.BubbleSize;

    static void WriteLabels(XElement made, DataLabels labels, string[] order)
    {
        made.Elements(C + "delete").Remove();
        if (labels.NumberFormat is { } code)
            Put(made, new XElement(C + "numFmt", new XAttribute("formatCode", code), new XAttribute("sourceLinked", "0")), order);
        else
            made.Elements(C + "numFmt").Remove();
        Set(made, "dLblPos", labels.Position == DataLabelPosition.Automatic ? null : Places[(int)labels.Position], order);
        foreach (var (name, shown) in new[] { ("showLegendKey", labels.LegendKey), ("showVal", labels.Value), ("showCatName", labels.Category), ("showSerName", labels.Series), ("showPercent", labels.Percent), ("showBubbleSize", labels.BubbleSize) })
            Set(made, name, shown, order);
        made.Elements(C + "separator").Remove();
        if (labels.Separator is { } between)
            Put(made, new XElement(C + "separator", between), order);
    }

    void CheckLabels(DataLabels labels)
    {
        if (Array.IndexOf(Allowed(Group), labels.Position) < 0)
            throw new InvalidOperationException($"The labels of a chart of the kind {Kind} cannot stand there.");
    }

    // --- The label of one point -----------------------------------------------------------------------------------------

    /// <summary>The order the pieces of the label of one point stand in.</summary>
    static readonly string[] OnePieces = ["idx", "delete", "layout", "tx", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "extLst"];

    /// <summary>The label of a point where it has one of its own: not one Excel writes out for older versions.</summary>
    XElement? OneLabel(int index) => Element.Element(C + "dLbls")?.Elements(C + "dLbl").FirstOrDefault(l => Number(l, "idx") == index && ChartExtensions.Find(l, "xForSave") == null);

    XElement MakeLabel(int index)
    {
        if (OneLabel(index) is { } had && !Flag(had, "delete", false))
            return had;
        var labels = LabelsOfPoints();
        labels.Elements(C + "dLbl").Where(l => Number(l, "idx") == index).ToList().ForEach(l => l.Remove());
        var made = new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", index.ToString(CultureInfo.InvariantCulture))));
        foreach (var piece in labels.Elements().Where(e => e.Name.LocalName is "numFmt" or "dLblPos" or "showLegendKey" or "showVal" or "showCatName" or "showSerName" or "showPercent" or "showBubbleSize" or "separator"))
            made.Add(new XElement(piece));
        if (labels.Elements(C + "dLbl").LastOrDefault(l => Number(l, "idx") < index) is { } before)
            before.AddAfterSelf(made);
        else
            labels.AddFirst(made);
        return made;
    }

    /// <summary>Whether a point has a label that says something of its own.</summary>
    internal bool HasOwnLabel(int index) => !Extended && OneLabel(index) is { } one && !Flag(one, "delete", false);

    /// <summary>A label with the looks of all, for one that gets a look of its own.</summary>
    XElement LookedLabel(int index)
    {
        var made = MakeLabel(index);
        foreach (var name in new[] { "spPr", "txPr" })
        {
            if (made.Element(C + name) == null && Element.Element(C + "dLbls")!.Element(C + name) is { } usual)
                Put(made, new XElement(usual), OnePieces);
        }
        if (ChartExtensions.Find(made, "spPr") == null && ChartExtensions.Find(Element.Element(C + "dLbls"), "spPr") is { } form)
            ChartExtensions.PutLabel(made, new XElement(form));
        return made;
    }

    internal DataLabels? LabelOf(int index)
    {
        if (Extended)
            return ExtendedLabels.Of(Element, index, chart.Sheet.Workbook.Culture);
        return OneLabel(index) is not { } one ? Labels : Flag(one, "delete", false) ? null : ReadLabels(one) is var said && (Says(said) || one.Element(C + "tx") != null) ? said : null;
    }

    internal void LabelOf(int index, DataLabels? value)
    {
        if (Extended)
        {
            ExtendedCharts.CheckLabels(chart, value);
            chart.Change(() => ExtendedLabels.Set(Element, index, value, chart.Sheet.Workbook.Culture));
            return;
        }
        if (value != null)
            CheckLabels(value);
        chart.Change(() =>
        {
            if (value is { } asked && Says(asked))
            {
                WriteLabels(MakeLabel(index), asked, OnePieces);
                return;
            }
            var labels = Element.Element(C + "dLbls");
            if (labels == null)
                return;
            labels.Elements(C + "dLbl").Where(l => Number(l, "idx") == index).ToList().ForEach(l => l.Remove());
            if (Labels == null && LabelCells == null)
            {
                // The last of them leaves none behind.
                if (labels.Element(C + "dLbl") == null)
                    labels.Remove();
                return;
            }
            var gone = new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", index.ToString(CultureInfo.InvariantCulture))), new XElement(C + "delete", new XAttribute("val", "1")));
            if (labels.Elements(C + "dLbl").LastOrDefault(l => Number(l, "idx") < index) is { } before)
                before.AddAfterSelf(gone);
            else
                labels.AddFirst(gone);
        }, LabelCells != null);
    }

    /// <summary>
    /// Gives the label of a point to all points: the parts it shows, its look, words of its own, how far it was moved and its size. Where the point has none, none of them has one. (Excel: Clone Current Label.)
    /// </summary>
    internal void SpreadLabel(int index, int count)
    {
        chart.Classic("the label of one point given to all");
        var labels = Element.Element(C + "dLbls") ?? throw new InvalidOperationException("The series has no labels.");
        chart.Change(() =>
        {
            if (LabelOf(index) == null)
            {
                labels.Remove();
                return;
            }
            var one = OneLabel(index);
            labels.Elements(C + "dLbl").Remove();
            if (one == null)
                return;
            foreach (var name in OnePieces.Where(n => n is not ("idx" or "delete" or "layout" or "tx" or "extLst")))
            {
                // Looks it does not say are those of all.
                if (one.Element(C + name) == null && name is "spPr" or "txPr")
                    continue;
                labels.Elements(C + name).Remove();
                if (one.Element(C + name) is { } piece)
                    Put(labels, new XElement(piece), ChartXml.Labels);
            }
            if (ChartExtensions.Find(one, "spPr") is { } form)
                ChartExtensions.PutLabel(labels, new XElement(form));
            else if (one.Element(C + "spPr") != null)
                ChartExtensions.Remove(labels, "spPr");
            // What the labels of all have no place for each says itself.
            if (one.Element(C + "tx") == null && one.Element(C + "layout")?.HasElements != true && ChartExtensions.Find(one, "layout") == null)
                return;
            for (var i = count - 1; i >= 0; i--)
            {
                var copy = new XElement(one);
                copy.Element(C + "idx")!.SetAttributeValue("val", i.ToString(CultureInfo.InvariantCulture));
                copy.Descendants().Where(e => e.Name.LocalName == "uniqueId").Select(e => e.Parent!).ToList().ForEach(e => e.Remove());
                labels.AddFirst(copy);
            }
        });
    }

    /// <summary>What a label says of its place or its size: two numbers, in shares of the chart.</summary>
    (double Across, double Down)? Laid(int index, bool size)
    {
        var layout = (size ? ChartExtensions.Find(OneLabel(index), "layout") : OneLabel(index)?.Element(C + "layout"))?.Element(C + "manualLayout");
        var (across, down) = size ? (Number(layout, "w"), Number(layout, "h")) : (Number(layout, "x"), Number(layout, "y"));
        return across == null && down == null ? null : (across ?? 0, down ?? 0);
    }

    internal (double Across, double Down)? LabelLaid(int index, bool size) => Extended ? null : Laid(index, size);

    internal void LabelLaid(int index, bool size, (double Across, double Down)? value)
    {
        chart.Classic(size ? "labels with a size of their own" : "labels moved from their places");
        if (value is { } given && !(double.IsFinite(given.Across) && double.IsFinite(given.Down) && (!size || given.Across > 0 && given.Down > 0)))
            throw new ArgumentOutOfRangeException(nameof(value), value, size ? "A label has a width and a height above 0." : "A label is moved by a number.");
        chart.Change(() =>
        {
            if (value is not { } laid)
            {
                if (OneLabel(index) is not { } label)
                    return;
                if (size)
                    ChartExtensions.Remove(label, "layout");
                else
                    label.Elements(C + "layout").Remove();
                return;
            }
            var layout = new XElement(C + "manualLayout", new XElement(C + (size ? "w" : "x"), new XAttribute("val", ChartXml.Text(laid.Across))), new XElement(C + (size ? "h" : "y"), new XAttribute("val", ChartXml.Text(laid.Down))));
            if (size)
                ChartExtensions.PutLabel(MakeLabel(index), new XElement(C15 + "layout", layout));
            else
                Put(MakeLabel(index), new XElement(C + "layout", layout), OnePieces);
        }, size);
    }

    internal string? CaptionOf(int index)
    {
        if (Extended || OneLabel(index)?.Element(C + "tx") is not { } text)
            return null;
        return text.Element(C + "rich") is { } rich ? string.Join("\n", rich.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? ""))))
            : ChartCaches.FormulaOf(text) is { } cell && Painting.ChartValues.Shown(chart.Sheet, cell) is { } shown ? shown : text.Descendants(C + "v").FirstOrDefault()?.Value;
    }

    internal string? CaptionFormulaOf(int index) => !Extended && ChartCaches.FormulaOf(OneLabel(index)?.Element(C + "tx")) is { } cell ? "=" + cell : null;

    internal void CaptionOf(int index, string? text, string? formula)
    {
        chart.Classic("labels with a text of their own");
        var cell = formula == null ? null : ChartSource.Line(chart.Sheet, formula);
        chart.Change(() =>
        {
            if (text == null && cell == null)
            {
                OneLabel(index)?.Elements(C + "tx").Remove();
                return;
            }
            var label = MakeLabel(index);
            // A label nobody asked to show anything shows its text for the value.
            if (!Shown.Any(s => chart.Says(label, s)))
                Set(label, "showVal", true, OnePieces);
            ChartExtensions.Remove(label, "dlblFieldTable");
            if (cell != null)
            {
                Put(label, new XElement(C + "tx", new XElement(C + "strRef", new XElement(C + "f", cell))), OnePieces);
                // The cell stands in a table of fields, too, by which versions that know these find it.
                var id = new Guid(0x4C46534C, (short)Index, (short)index, new byte[8]);
                ChartExtensions.PutLabel(label, new XElement(C15 + "dlblFieldTable", new XElement(C15 + "dlblFTEntry", new XElement(C15 + "txfldGUID", id.ToString("B").ToUpperInvariant()), new XElement(C15 + "f", cell))));
            }
            else
            {
                var had = label.Element(C + "tx")?.Element(C + "rich");
                // The way the labels of all are turned it has to say itself.
                var turned = LabelElement.Element(C + "txPr")?.Element(A + "bodyPr") is { } all && ((string?)all.Attribute("rot") is not (null or "0") || (string?)all.Attribute("vert") is not (null or "horz")) ? all : null;
                var body = had?.Element(A + "bodyPr") ?? label.Element(C + "txPr")?.Element(A + "bodyPr") ?? turned ?? new XElement(A + "bodyPr");
                var look = had != null ? had.Element(A + "p")?.Element(A + "pPr") : (label.Element(C + "txPr") ?? label.Element(C + "spPr")) != null ? Chart.UsualLetters(label) : null;
                var letters = had?.Descendants(A + "rPr").FirstOrDefault() ?? new XElement(A + "rPr", new XAttribute("lang", "en-US"));
                Put(label, new XElement(C + "tx", new XElement(C + "rich", new XElement(body), new XElement(A + "lstStyle"), text!.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n')
                    .Select(line => new XElement(A + "p", look == null ? null : new XElement(look), line.Length > 0 ? new XElement(A + "r", new XElement(letters), new XElement(A + "t", line)) : null)))), OnePieces);
            }
            ChartExtensions.SetLabel(label, "showDataLabelsRange", LabelCells != null);
        }, true);
    }

    internal void AddField(int index, LabelField field, string? formula)
    {
        chart.Classic("fields in labels");
        if (field == LabelField.Cell != (formula != null))
            throw new ArgumentException("A field for the text of a cell names it, the others do not.", nameof(formula));
        if (field == LabelField.CellRange && LabelCells == null)
            throw new InvalidOperationException("The series takes no labels from cells.");
        var points = Group.Name.LocalName is "scatterChart" or "bubbleChart";
        var (type, usual) = field switch
        {
            LabelField.Value => points ? ("YVALUE", "[Y VALUE]") : ("VALUE", "[VALUE]"), LabelField.Category => points ? ("XVALUE", "[X VALUE]") : ("CATEGORYNAME", "[CATEGORY NAME]"), LabelField.Series => ("SERIESNAME", "[SERIES NAME]"),
            LabelField.Percent => ("PERCENTAGE", "[PERCENTAGE]"), LabelField.BubbleSize => ("BUBBLESIZE", "[BUBBLE SIZE]"), LabelField.CellRange => ("CELLRANGE", "[CELLRANGE]"), LabelField.Cell => ("CELLREF", "[CELLREF]"),
            _ => throw new ArgumentOutOfRangeException(nameof(field), field, "A label has no such field."),
        };
        var cell = formula == null ? null : ChartSource.Line(chart.Sheet, formula);
        chart.Change(() =>
        {
            var label = MakeLabel(index);
            if (!Shown.Any(s => chart.Says(label, s)))
                Set(label, "showVal", true, OnePieces);
            if (label.Element(C + "tx")?.Element(C + "rich") is not { } rich)
            {
                // A text of a cell goes, with its place in the table of fields.
                ChartExtensions.Remove(label, "dlblFieldTable");
                Put(label, new XElement(C + "tx", rich = new XElement(C + "rich", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p"))), OnePieces);
            }
            var paragraph = rich.Elements(A + "p").Last();
            var letters = paragraph.Elements().LastOrDefault(e => e.Element(A + "rPr") != null)?.Element(A + "rPr") ?? new XElement(A + "rPr", new XAttribute("lang", "en-US"));
            paragraph.Elements(A + "endParaRPr").Remove();
            // The fields of a label are told apart by their number: a file says for each of a cell which cell it is.
            var id = new Guid(0x4C46534C, (short)Index, (short)rich.Descendants(A + "fld").Count(), BitConverter.GetBytes((long)index)).ToString("B").ToUpperInvariant();
            paragraph.Add(new XElement(A + "fld", new XAttribute("id", id), new XAttribute("type", type), new XElement(letters), new XElement(A + "pPr"), new XElement(A + "t", usual)),
                new XElement(A + "endParaRPr", letters.Attribute("lang")));
            var table = ChartExtensions.Find(label, "dlblFieldTable") ?? ChartExtensions.PutLabel(label, new XElement(C15 + "dlblFieldTable"));
            if (cell != null)
                table.Add(new XElement(C15 + "dlblFTEntry", new XElement(C15 + "txfldGUID", id), new XElement(C15 + "f", cell)));
            ChartExtensions.SetLabel(label, "showDataLabelsRange", LabelCells != null);
        }, true);
    }

    internal ChartText LabelTextOf(int index) => Extended
        ? new(() => ExtendedLabels.Own(Element, index, "txPr") ?? LabelElement, c => chart.Change(() =>
        {
            ExtendedLabels.Looked(Element, index, "txPr");
            c();
        }), ExtendedXml.Labels)
        : new(() => OneLabel(index) ?? LabelElement, c => chart.Change(() =>
        {
            Lettered(LookedLabel(index));
            c();
        }), OnePieces) { Written = true, Else = () => LabelElement };

    /// <summary>
    /// A text of its own, which so far looks as the labels do, takes their letters over once the label has a look of its own: the
    /// first line all of them.
    /// </summary>
    static void Lettered(XElement label)
    {
        if (label.Element(C + "tx")?.Element(C + "rich") is not { } text || text.Elements(A + "p").Any(p => p.Element(A + "pPr") != null))
            return;
        if (label.Element(C + "txPr")?.Element(A + "bodyPr") is { } body)
            text.Element(A + "bodyPr")?.ReplaceWith(new XElement(body));
        var look = label.Element(C + "txPr")?.Element(A + "p")?.Element(A + "pPr");
        foreach (var line in text.Elements(A + "p"))
        {
            line.AddFirst(look != null ? new XElement(look) : new XElement(A + "pPr", new XElement(A + "defRPr")));
            look = null;
        }
    }

    internal ShapeLook LabelLookOf(int index) => Extended
        ? new(() => ExtendedLabels.Own(Element, index, "spPr") ?? LabelElement, "spPr", c => chart.Change(() =>
        {
            ExtendedLabels.Looked(Element, index, "spPr");
            c();
        }), 9525, ExtendedXml.Labels) { Home = chart.Home }
        : new(() => OneLabel(index) ?? LabelElement, "spPr", c => chart.Change(() =>
        {
            Lettered(LookedLabel(index));
            c();
        }), 9525, OnePieces) { Home = chart.Home };
}

public sealed partial class ChartPoint
{
    /// <summary>What the label of the point says: something of its own, or what those of the series do. Null for a point without a label.</summary>
    public DataLabels? Label { get => series.LabelOf(Index); set => series.LabelOf(Index, value); }

    /// <summary>A text of its own the label of the point shows in place of its values, lines apart by line breaks; null for none.</summary>
    public string? Caption { get => series.CaptionOf(Index); set => series.CaptionOf(Index, value, null); }

    /// <summary>The cell whose text the label of the point shows: =Sheet1!$A$1; null for none.</summary>
    public string? CaptionFormula { get => series.CaptionFormulaOf(Index); set => series.CaptionOf(Index, null, value); }

    /// <summary>
    /// Adds a field to the end of the label's own text, which shows what it stands for as it is at the time: after
    /// <c>Caption = "Record: "</c> the value, say. A label without a text of its own shows the field alone.
    /// </summary>
    /// <param name="cell">The cell whose text a field of the kind <see cref="LabelField.Cell"/> shows: =Sheet1!$A$1.</param>
    public void AddField(LabelField field, string? cell = null) => series.AddField(Index, field, cell);

    /// <summary>
    /// How far the label of the point is moved to the right and down from where the chart puts it, in shares of the chart's width and
    /// height; null for one that is not moved. No label leaves the chart, however far it is moved.
    /// </summary>
    public (double Right, double Down)? LabelOffset { get => series.LabelLaid(Index, false); set => series.LabelLaid(Index, false, value); }

    /// <summary>The size the label of the point was given, in shares of the chart's width and height; null for one as large as its text.</summary>
    public (double Width, double Height)? LabelSize { get => series.LabelLaid(Index, true); set => series.LabelLaid(Index, true, value); }

    /// <summary>How the letters of the point's label look.</summary>
    public ChartText LabelText => series.LabelTextOf(Index);

    internal bool HasOwnLabel => series.HasOwnLabel(Index);

    public ShapeLook LabelLook => series.LabelLookOf(Index);

    // --- The sign at the point ------------------------------------------------------------------------------------------

    /// <summary>The marker of the point, made with the look of the series' own.</summary>
    XElement MarkerMade()
    {
        var made = Made(false);
        if (made.Element(C + "marker") is { } marker && marker.Element(C + "spPr") != null)
            return marker;
        var look = series.Element.Element(C + "marker")?.Element(C + "spPr") is { } usual ? new XElement(usual) : chart.IsPlain ? new XElement(C + "spPr") : ChartMarkup.Parse(ChartMarkup.MarkerLook(series.Index));
        marker = new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "circle")), new XElement(C + "size", new XAttribute("val", "5")), look);
        Put(made, marker, Point);
        return marker;
    }

    XElement? MarkerOwn => Own?.Element(C + "marker") ?? series.Element.Element(C + "marker");

    /// <summary>What is said of the look of the point's marker; null for nothing.</summary>
    internal XElement? MarkerSaid => MarkerOwn?.Element(C + "spPr");

    /// <summary>The sign at the point of a line.</summary>
    public MarkerSymbol Marker
    {
        get => series.Extended ? MarkerSymbol.None : ChartSeries.SymbolOf(MarkerOwn);
        set
        {
            if (!series.Drawn || series.Extended)
                throw new InvalidOperationException("Only the points of a line have markers.");
            chart.Change(() =>
            {
                if (value == MarkerSymbol.None)
                {
                    Put(Made(false), new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "none"))), Point);
                    return;
                }
                var marker = MarkerMade();
                if (value == MarkerSymbol.Automatic)
                    marker.Elements(C + "symbol").Remove();
                else
                    Set(marker, "symbol", value.ToString().ToLowerInvariant(), ChartXml.Marker);
            });
        }
    }

    /// <summary>The size of the point's marker in points, 2 to 72.</summary>
    public int MarkerSize
    {
        get => (int)(Number(MarkerOwn, "size") ?? 5);
        set
        {
            if (value is < 2 or > 72)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A marker is 2 to 72 points large.");
            if (Marker == MarkerSymbol.None)
                throw new InvalidOperationException("The point has no marker.");
            var symbol = Val(MarkerOwn, "symbol");
            chart.Change(() =>
            {
                var own = Own?.Element(C + "marker") != null;
                var marker = MarkerMade();
                if (!own)
                    Set(marker, "symbol", symbol, ChartXml.Marker);
                Set(marker, "size", value.ToString(CultureInfo.InvariantCulture), ChartXml.Marker);
            });
        }
    }

    /// <summary>The fill and the line of the point's marker.</summary>
    public ShapeLook MarkerLook => new(() => MarkerOwn ?? (Marker != MarkerSymbol.None ? new XElement(C + "marker") : throw new InvalidOperationException("The point has no marker.")), "spPr", c => chart.Change(() =>
    {
        MarkerMade();
        c();
    }), 9525, ChartXml.Marker) { Home = chart.Home };

    /// <summary>Whether the point of a pie with a second plot stands in that one. The points are chosen one by one then (<see cref="PieSplitKind.Chosen"/>).</summary>
    public bool InSecondPlot
    {
        get => series.Element.Parent is { Name.LocalName: "ofPieChart" } group && (Val(group, "splitType") != "cust" ? ChartGroup.Second(group).Contains(Index)
            : group.Element(C + "custSplit")?.Elements(C + "secondPiePt").Any(p => (string?)p.Attribute("val") == Index.ToString(CultureInfo.InvariantCulture)) ?? false);
        set
        {
            if (series.Extended || series.Element.Parent is not { Name.LocalName: "ofPieChart" } group)
                throw new InvalidOperationException("Only a pie with a second plot has points in it.");
            chart.Change(() =>
            {
                var chosen = ChartGroup.Choose(group);
                chosen.Elements(C + "secondPiePt").Where(p => (string?)p.Attribute("val") == Index.ToString(CultureInfo.InvariantCulture)).Remove();
                if (!value)
                    return;
                var made = new XElement(C + "secondPiePt", new XAttribute("val", Index.ToString(CultureInfo.InvariantCulture)));
                if (chosen.Elements(C + "secondPiePt").LastOrDefault(p => Editing.SheetSections.Number(p, "val") < Index) is { } before)
                    before.AddAfterSelf(made);
                else
                    chosen.AddFirst(made);
            });
        }
    }
}
