using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

// What a chart leaves out of its cells: series, categories, names. It keeps them all the same, to show them again.
public sealed partial class Chart
{
    /// <summary>All series of the chart in their order, those that are filtered out as well.</summary>
    public IReadOnlyList<ChartSeries> AllSeries => Extended ? Series : [.. Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName)).SelectMany(ChartSeries.In).OrderBy(s => Number(s, "order") ?? 0).Select(s => new ChartSeries(this, s))];

    /// <summary>The categories that are filtered out, by their numbers from 0.</summary>
    public IReadOnlyList<int> FilteredCategories
    {
        get
        {
            if (Extended || Series.FirstOrDefault() is not { } first || first.Element.Element(C + "val") is not { } values && (values = first.Element.Element(C + "yVal")) == null)
                return [];
            return ChartExtensions.References(first.Element).FirstOrDefault(r => r.Parent == values) is { } reference && ChartCaches.Full(reference) is { } all && reference.Element(C + "f")?.Value is { } shown && all != shown
                ? Left(all, shown) : [];
        }
    }

    /// <summary>The numbers of the cells of a line that another reference leaves out.</summary>
    List<int> Left(string all, string shown)
    {
        if (ChartCells.Of(Sheet, all) is not { } cells || ChartCells.Of(Sheet, shown) is not { } some)
            return [];
        var kept = some.Places().Take(1 << 20).ToHashSet();
        return [.. cells.Places().Take(1 << 20).Select((place, index) => (place, index)).Where(c => !kept.Contains(c.place)).Select(c => c.index)];
    }

    /// <summary>Filters a category out of all series of the chart, or shows it again.</summary>
    /// <param name="index">The number of the category from 0, those counted that are filtered out.</param>
    public void FilterCategory(int index, bool filtered = true)
    {
        Classic("categories to filter");
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        if (Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D)
            throw new InvalidOperationException("The points of this kind of chart have no categories.");
        var out_ = FilteredCategories.ToHashSet();
        if (!(filtered ? out_.Add(index) : out_.Remove(index)))
            return;
        Change(() =>
        {
            foreach (var series in AllSeries)
            {
                foreach (var reference in ChartExtensions.References(series.Element).Where(r => r.Parent!.Name.LocalName != "tx"))
                    Filter(reference, out_);
                if (ChartExtensions.Find(series.Element, "datalabelsRange") is { } labels)
                    FilterLabels(labels, out_);
            }
        }, true);
    }

    /// <summary>Leaves cells out of a reference, which keeps the whole of it in an extension.</summary>
    void Filter(XElement reference, HashSet<int> left)
    {
        if (ChartCaches.Full(reference) is not { } all || Without(all, left) is not { } shown)
            return;
        ChartExtensions.Remove(reference, "fullRef");
        var aside = ChartExtensions.Find(reference, "formulaRef");
        if (left.Count > 0)
        {
            var full = new XElement(ChartExtensions.C15 + "fullRef", new XElement(ChartExtensions.C15 + "sqref", all));
            if (aside != null)
                aside.AddBeforeSelf(full);
            else
                reference.AddFirst(new XElement(C + "extLst", ChartExtensions.Made(full)));
        }
        if (aside != null)
            aside.Element(ChartExtensions.C15 + "sqref")!.Value = shown;
        else
            reference.Element(C + "f")!.Value = shown;
    }

    void FilterLabels(XElement range, HashSet<int> left)
    {
        var (names, f) = (ChartExtensions.C15, range.Element(ChartExtensions.C15 + "f"));
        if (f == null)
            return;
        var had = range.Elements(C + "extLst").Elements(C + "ext").Elements(names + "fullRef").FirstOrDefault();
        var all = had?.Element(names + "sqref")?.Value ?? f.Value;
        if (Without(all, left) is not { } shown)
            return;
        range.Elements(C + "extLst").Remove();
        f.Value = shown;
        if (left.Count > 0)
            range.Add(new XElement(C + "extLst", ChartExtensions.Made(new XElement(names + "fullRef", new XElement(names + "sqref", all)))));
    }

    /// <summary>The cells of a reference without some of its lines: (Sheet1!$A$2,Sheet1!$A$4). Null for one that leads nowhere.</summary>
    string? Without(string all, HashSet<int> left)
    {
        if (left.Count == 0)
            return all;
        if (ChartSource.Cells(Sheet, all) is not var (sheet, range) || ChartCells.Of(Sheet, all) is not { IsPlain: true })
            return null;
        var down = range.LastRow > range.Row || range.Columns == 1;
        var areas = new List<string>();
        for (int at = 0, count = down ? range.Rows : range.Columns; at < count; at++)
        {
            if (left.Contains(at))
                continue;
            var last = at;
            while (last + 1 < count && !left.Contains(last + 1))
                last++;
            areas.Add(sheet.Absolute(down ? new RangeRef(range.Row + at, range.Column, range.Row + last, range.LastColumn) : new RangeRef(range.Row, range.Column + at, range.LastRow, range.Column + last)));
            at = last;
        }
        return areas.Count switch { 0 => null, 1 => areas[0], _ => $"({string.Join(",", areas)})" };
    }

    /// <summary>Whether the points are named by the cells beside the values; if not, they are numbered.</summary>
    public bool ShowsCategoryNames
    {
        get => Extended || !AllSeries.Any(s => ChartCaches.AsideOf(s.Element, "cat") != null);
        set => Name("cat", value, null);
    }

    /// <summary>Whether the series are named by the cells beside the values; if not, they are numbered.</summary>
    public bool ShowsSeriesNames
    {
        get => Extended || !AllSeries.Any(s => ChartCaches.AsideOf(s.Element, "tx") != null);
        set => Name("tx", value, null);
    }

    /// <summary>The one line of several lines of cells that names the points, from the outermost, 0; null where all of them do.</summary>
    public int? CategoryNameLevel
    {
        get => Extended || Series.FirstOrDefault()?.Element.Element(C + "cat")?.Elements().FirstOrDefault() is not { } reference || ChartExtensions.Find(reference, "levelRef")?.Element(ChartExtensions.C15 + "sqref")?.Value is not { } level
            || ChartCaches.Full(reference) is not { } all || ChartSource.Cells(Sheet, all) is not var (_, whole) || ChartSource.Cells(Sheet, level) is not var (_, line) ? null
            : line.Column - whole.Column + (line.Row - whole.Row);
        set => Name("cat", true, value);
    }

    /// <summary>Has names shown, all levels of them or one, or put aside.</summary>
    void Name(string piece, bool shown, int? level)
    {
        Classic("names to put aside");
        ArgumentOutOfRangeException.ThrowIfNegative(level ?? 0);
        Change(() =>
        {
            foreach (var element in AllSeries.Select(s => s.Element).ToList())
            {
                if (element.Element(C + piece) is { } holder)
                {
                    if (!shown)
                        ChartCaches.PutAside(element, holder);
                    else if (piece == "cat" && holder.Elements().FirstOrDefault() is { } reference)
                        Level(reference, level);
                }
                else if (shown && ChartCaches.FormulaOf(ChartCaches.AsideOf(element, piece)) is { } formula)
                {
                    ChartCaches.Release(element, piece);
                    var made = new XElement(C + "strRef", new XElement(C + "f", formula));
                    Put(element, new XElement(C + piece, made), ChartXml.Series);
                    if (piece == "cat")
                        Level(made, level);
                }
            }
        }, true);
    }

    void Level(XElement reference, int? level)
    {
        if (ChartCaches.Full(reference) is not { } all || reference.Element(C + "f") is not { } formula)
            return;
        ChartExtensions.Remove(reference, "levelRef");
        ChartExtensions.Remove(reference, "fullRef");
        formula.Value = all;
        if (level is not { } number || ChartSource.Cells(Sheet, all) is not var (sheet, range) || ChartCells.Of(Sheet, all) is not { IsPlain: true, HasBlock: true })
            return;
        // The levels lie across the points.
        var down = Series[0].Values is not { } values || ChartCells.Of(Sheet, values)?.Down is not false;
        if (number >= (down ? range.Columns : range.Rows))
            throw new ArgumentOutOfRangeException(nameof(level), level, "The names have no such level.");
        var line = sheet.Absolute(down ? range with { Column = range.Column + number, LastColumn = range.Column + number } : range with { Row = range.Row + number, LastRow = range.Row + number });
        XElement Said(string name, string cells) => new(ChartExtensions.C15 + name, new XElement(ChartExtensions.C15 + "sqref", cells));
        reference.AddFirst(new XElement(C + "extLst", ChartExtensions.Made(Said("fullRef", all), Said("levelRef", line))));
        formula.Value = line;
    }
}

public sealed partial class ChartSeries
{
    /// <summary>The words filtered series of a group stand in.</summary>
    static string FilteredName(XElement group) => "filtered" + group.Name.LocalName switch
    {
        "barChart" or "bar3DChart" => "Bar", "areaChart" or "area3DChart" => "Area", "scatterChart" => "Scatter", "bubbleChart" => "Bubble", "radarChart" => "Radar",
        "surfaceChart" or "surface3DChart" => "Surface", "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart" => "Pie", _ => "Line",
    } + "Series";

    /// <summary>The series of a group, those that are filtered out as well.</summary>
    internal static IEnumerable<XElement> In(XElement group) => group.Elements(C + "ser").Concat(group.Elements(C + "extLst").Elements(C + "ext").Elements()
        .Where(e => e.Name.Namespace == ChartExtensions.C15 && e.Name.LocalName.StartsWith("filtered", StringComparison.Ordinal)).Elements(ChartExtensions.C15 + "ser"));

    /// <summary>
    /// Whether the series is filtered out: the chart does not show it, and keeps it with its cells and its look to show it again.
    /// It is not among <see cref="Chart.Series"/> then, only among <see cref="Chart.AllSeries"/>.
    /// </summary>
    public bool Filtered
    {
        get => !Extended && Element.Name.Namespace == ChartExtensions.C15;
        set
        {
            chart.Classic("series to filter");
            if (value == Filtered)
                return;
            chart.Change(() =>
            {
                var (moved, group) = (Element, Group);
                if (value)
                {
                    moved.Remove();
                    moved.Name = ChartExtensions.C15 + "ser";
                    // Its references are said as those of what does not show.
                    foreach (var reference in ChartExtensions.References(moved).ToList())
                    {
                        if (reference.Element(C + "f") is not { } formula)
                            continue;
                        var said = new XElement(ChartExtensions.C15 + "formulaRef", new XElement(ChartExtensions.C15 + "sqref", formula.Value));
                        formula.Remove();
                        if (reference.Element(C + "extLst")?.Element(C + "ext") is { } extension)
                            extension.Add(said);
                        else
                            reference.AddFirst(new XElement(C + "extLst", ChartExtensions.Made(said)));
                    }
                    var name = ChartExtensions.C15 + FilteredName(group);
                    var wrapped = new XElement(name, moved);
                    var others = ChartExtensions.All(group, name.LocalName).ToList();
                    var order = Number(moved, "order") ?? 0;
                    if (others.LastOrDefault(o => (Number(o.Element(ChartExtensions.C15 + "ser"), "order") ?? 0) < order) is { } before)
                        before.AddAfterSelf(wrapped);
                    else if (others is [var next, ..])
                        next.AddBeforeSelf(wrapped);
                    else
                        ChartExtensions.List(group).AddFirst(ChartExtensions.Made(wrapped));
                }
                else
                {
                    var wrapped = moved.Parent!;
                    moved.Remove();
                    var (extension, list) = (wrapped.Parent!, wrapped.Parent!.Parent!);
                    wrapped.Remove();
                    if (!extension.HasElements)
                        extension.Remove();
                    if (!list.HasElements)
                        list.Remove();
                    moved.Name = C + "ser";
                    foreach (var reference in ChartExtensions.References(moved).ToList())
                    {
                        if (ChartExtensions.Find(reference, "formulaRef")?.Element(ChartExtensions.C15 + "sqref")?.Value is not { } formula)
                            continue;
                        ChartExtensions.Remove(reference, "formulaRef");
                        var said = new XElement(C + "f", formula);
                        if (reference.Element(C + "extLst") is { } rest)
                            rest.AddAfterSelf(said);
                        else
                            reference.AddFirst(said);
                    }
                    var order = Number(moved, "order") ?? 0;
                    if (group.Elements(C + "ser").LastOrDefault(s => (Number(s, "order") ?? 0) < order) is { } before)
                        before.AddAfterSelf(moved);
                    else if (group.Elements(C + "ser").FirstOrDefault() is { } next)
                        next.AddBeforeSelf(moved);
                    else
                        Put(group, moved, Charts.ChartXml.Group);
                }
                element = moved;
            }, true);
        }
    }
}
