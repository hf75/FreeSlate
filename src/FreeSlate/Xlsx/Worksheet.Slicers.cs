using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>The slicers on the sheet, in the order of the file.</summary>
    public IReadOnlyList<Slicer> Slicers => Shown("slicer", "slicers", (part, element) => new Slicer(this, part, element));

    /// <summary>The timelines on the sheet, in the order of the file.</summary>
    public IReadOnlyList<Timeline> Timelines => Shown("timeline", "timelines", (part, element) => new Timeline(this, part, element));

    /// <summary>The slicer of a name on the sheet (letters in either case); null where there is none.</summary>
    public Slicer? Slicer(string name) => Slicers.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The timeline of a name on the sheet (letters in either case); null where there is none.</summary>
    public Timeline? Timeline(string name) => Timelines.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Puts a slicer of a table's column on the sheet, at a place in points: a button for each value of the column, which
    /// filters the table as its own list of values does. The table may stand on any sheet of the workbook.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <param name="column">The column's name.</param>
    /// <param name="left">The slicer's left side, in points from that of the sheet.</param>
    /// <param name="top">Its top.</param>
    /// <param name="width">Its width in points; 144 without it.</param>
    /// <param name="height">Its height in points; without it as much as its header and eight items take.</param>
    /// <param name="name">Its name, which no other slicer has; null for the column's, with a number behind it where that is taken.</param>
    /// <param name="caption">The text of its header; null for the column's name.</param>
    /// <exception cref="ArgumentException">The table has no such column.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected, or another slicer has the name.</exception>
    public Slicer AddSlicer(Table table, string column, double left, double top, double? width = null, double? height = null, string? name = null, string? caption = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        Ready(table.Sheet.Workbook, left, top, width, height, name);
        return AddSlicer(SlicerMaker.Filter(table, column, null), left, top, width, height, name, caption);
    }

    /// <summary>
    /// Puts a slicer of a field of a pivot table on the sheet, at a place in points: a button for each item of the field,
    /// which hides the others in the table, whether the table shows the field or not.
    /// </summary>
    /// <param name="table">The pivot table.</param>
    /// <param name="field">The field by its name (the header of its column in the source) or its caption; for a table on the data model a column of any of its tables, "Products[Color]", or a level of a hierarchy, "Dates[Calendar][Quarter]".</param>
    /// <inheritdoc cref="AddSlicer(Table, string, double, double, double?, double?, string?, string?)"/>
    public Slicer AddSlicer(PivotTable table, string field, double left, double top, double? width = null, double? height = null, string? name = null, string? caption = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(field);
        Ready(table.Workbook, left, top, width, height, name);
        return SlicerMaker.Show(this, SlicerMaker.Known(table, field) ?? SlicerMaker.Filter(table, field, null), left, top, width, height, name, caption, table.IsOnModel ? table.Meant(field).Level : null);
    }

    /// <summary>Puts another slicer of a filter on the sheet, at a place in points: all slicers of a filter show and set the same.</summary>
    /// <inheritdoc cref="AddSlicer(Table, string, double, double, double?, double?, string?, string?)"/>
    /// <param name="level">For a hierarchy of the data model the level whose members it shows, 1 for the first; without it that of the other slicers of the filter.</param>
    public Slicer AddSlicer(SlicerCache cache, double left, double top, double? width = null, double? height = null, string? name = null, string? caption = null, int? level = null)
    {
        ArgumentNullException.ThrowIfNull(cache);
        return SlicerMaker.Show(this, cache, left, top, width, height, name, caption, level);
    }

    /// <summary>
    /// Puts a timeline of a field of dates of a pivot table on the sheet, at a place in points: a band of months on which a
    /// period is chosen that the table shows alone.
    /// </summary>
    /// <param name="table">The pivot table.</param>
    /// <param name="field">The field by its name or its caption.</param>
    /// <param name="left">The timeline's left side, in points from that of the sheet.</param>
    /// <param name="top">Its top.</param>
    /// <param name="width">Its width in points; 262.5 without it.</param>
    /// <param name="height">Its height in points; 108 without it, as much as its parts take.</param>
    /// <param name="name">Its name, which no other slicer or timeline has; null for the field's, with a number behind it where that is taken.</param>
    /// <param name="caption">The text of its header; null for the field's name.</param>
    /// <exception cref="ArgumentException">The table has no such field.</exception>
    /// <exception cref="InvalidOperationException">The field holds other values than dates, a sheet is protected, or another slicer has the name.</exception>
    public Timeline AddTimeline(PivotTable table, string field, double left, double top, double? width = null, double? height = null, string? name = null, string? caption = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(field);
        Ready(table.Workbook, left, top, width, height, name);
        return AddTimeline(SlicerMaker.KnownTimeline(table, field) ?? SlicerMaker.Timeline(table, field, null), left, top, width, height, name, caption);
    }

    /// <summary>Puts another timeline of a filter on the sheet, at a place in points.</summary>
    /// <inheritdoc cref="AddTimeline(PivotTable, string, double, double, double?, double?, string?, string?)"/>
    public Timeline AddTimeline(TimelineCache cache, double left, double top, double? width = null, double? height = null, string? name = null, string? caption = null)
    {
        ArgumentNullException.ThrowIfNull(cache);
        return SlicerMaker.Show(this, cache, left, top, width, height, name, caption);
    }

    /// <summary>Refuses what no slicer can be made with, before a filter is made for it.</summary>
    void Ready(Workbook book, double left, double top, double? width, double? height, string? name)
    {
        SlicerMaker.Ready(this, book, name);
        Points(left, top, width ?? 1, height ?? 1);
    }

    /// <summary>Puts the object of a slicer or a timeline on the sheet, with its entry in the sheet's part of them.</summary>
    internal void AddFrame(FilterKind kind, string name, double left, double top, double width, double height, Func<System.Xml.Linq.XElement> entry)
    {
        var box = Points(left, top, width, height);
        SlicerParts.AddEntry(this, kind, entry());
        // One of a table keeps its place when cells move, those of pivot tables move with them (measured).
        AddObject(box, kind == FilterKind.TableSlicer ? "absolute" : "oneCell", "", (_, id, _) => SlicerFrames.Object(Workbook.Culture, kind, id, name, box));
    }

    List<T> Shown<T>(string kind, string root, Func<string, System.Xml.Linq.XElement, T> make)
    {
        var list = new List<T>();
        if (Part == null)
            return list;
        foreach (var relationship in Workbook.Package.Relationships(Part))
        {
            if (!relationship.Is(kind) || relationship.External || SlicerMarkup.Read(Workbook, relationship.Target, root) is not { } parent)
                continue;
            foreach (var element in parent.Children(kind))
                list.Add(make(relationship.Target, element));
        }
        return list;
    }
}
