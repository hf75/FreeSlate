using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// The words of the scripts about slicers and timelines (27-slicers, 28-pivot-slicers): lists with their tables and
/// pivot tables, the filters and what shows them, and what is chosen in them.
/// </summary>
public sealed class SlicerWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    static readonly object Missing = Type.Missing;

    /// <summary>The list the scripts work on. A row has no region, one a product no other has.</summary>
    static readonly string[] Sales =
    [
        "Region|Product|Date|Qty",
        "North|Pens|2023-11-14|12", "South|Ink|2023-12-05|7", "East|Pens|2024-01-09|20", "West|Chalk|2024-01-31|5", "North|Ink|2024-02-10|9", "North|Paper|2024-03-05|14",
        "South|Pens|2024-03-09|3", "East|Paper|2024-05-20|11", "|Ink|2024-06-30|6", "West|Pens|2024-08-15|8", "South|Tape|2024-11-02|10", "East|Ink|2025-02-17|4",
    ];

    static DateTime Day(string text) => DateTime.ParseExact(text, "yyyy-MM-dd", Invariant);

    static double Points(string text) => double.Parse(text, Invariant);

    static int Whole(string text) => int.Parse(text, Invariant);

    static string[] Listed(MakeLine line, string key) => line.Get(key)?.Split(',') ?? [];

    // ---------------------------------------------------------------- the engine

    static PivotTable Report(Workbook book, string name) => book.PivotTable(name) ?? throw new ArgumentException("no report " + name);

    static PivotField Field(Workbook book, MakeLine line) => Report(book, line[0]).Field(line[1]) ?? throw new ArgumentException("no field " + line[1]);

    static SlicerCache Filter(Workbook book, string name) =>
        book.Slicer(name)?.Cache ?? book.SlicerCaches.FirstOrDefault(c => c.Name == name) ?? throw new ArgumentException("no filter " + name);

    static TimelineCache? Period(Workbook book, string name) => book.Timeline(name)?.Cache ?? book.TimelineCaches.FirstOrDefault(c => c.Name == name);

    static PivotAxis Axis(string name) => name switch { "rows" => PivotAxis.Row, "columns" => PivotAxis.Column, "pages" => PivotAxis.Page, _ => PivotAxis.None };

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "sales":
                {
                    var first = CellRef.Parse(line[0]);
                    for (var r = 0; r < Sales.Length; r++)
                    {
                        var cells = Sales[r].Split('|');
                        for (var c = 0; c < cells.Length; c++)
                        {
                            if (cells[c].Length > 0)
                                sheet.SetValue(first.Row + r, first.Column + c, r == 0 || c < 2 ? cells[c] : c == 2 ? DateSerial.FromDateTime(Day(cells[c]), false) : Points(cells[c]));
                        }
                    }
                    sheet.Format(new RangeRef(first.Row + 1, first.Column + 2, first.Row + Sales.Length - 1, first.Column + 2), new FormatChange { NumberFormat = "yyyy-mm-dd" });
                    if (line.Get("table") is { } name)
                        sheet.AddTable(new RangeRef(first.Row, first.Column, first.Row + Sales.Length - 1, first.Column + 3), name);
                    return true;
                }
            case "table":
                sheet.AddTable(line[0], line[1]);
                return true;
            case "table-column":
                Table(line[0]).Column(line[1]).Name = line[2];
                return true;
            case "table-name":
                Table(line[0]).Name = line[1];
                return true;
            case "table-resize":
                Table(line[0]).Resize(line[1]);
                return true;
            case "table-range":
                Table(line[0]).ConvertToRange();
                return true;
            case "table-delete":
                Table(line[0]).Delete();
                return true;
            case "table-filter":
                Table(line[0]).AutoFilter(line[1], line.Get("top") is { } count ? ColumnFilter.Top(Points(count)) : line.Get("like") is { } like ? ColumnFilter.Matching(like) : line.Words.Count > 2 ? ColumnFilter.Equal([.. line.Words.Skip(2)]) : null);
                return true;
            case "table-show":
                Table(line[0]).ShowAllData();
                return true;
            case "table-sort":
                Table(line[0]).Sort(Table(line[0]).Key(line[1], line.Flag("descending") ?? false));
                return true;
            case "insert-rows":
                sheet.InsertRows(Whole(line[0]) - 1, Whole(line[1]));
                return true;
            case "delete-rows":
                sheet.DeleteRows(Whole(line[0]) - 1, Whole(line[1]));
                return true;
            case "insert-columns":
                sheet.InsertColumns(Whole(line[0]) - 1, Whole(line[1]));
                return true;
            case "delete-columns":
                sheet.DeleteColumns(Whole(line[0]) - 1, Whole(line[1]));
                return true;
            case "copy-sheet":
                book.RenameSheet(book.CopySheet(sheet, after: book.Sheets[^1]), line[0]);
                return true;
            case "delete-sheet":
                book.DeleteSheet(book.Sheet(line[0])!);
                return true;
            case "rename-sheet":
                book.RenameSheet(sheet, line[0]);
                return true;
            case "report":
                {
                    var from = line.Get("from") ?? "Sales";
                    var table = book.PivotTable(from) is { } other ? sheet.AddPivotTable(line[0], other.Cache, line[1]) : sheet.AddPivotTable(line[0], from, line[1]);
                    if (line.Flag("fit") is { } fit)
                        table.AutoFit = fit;
                    foreach (var name in Listed(line, "rows"))
                        table.AddRowField(name);
                    foreach (var name in Listed(line, "columns"))
                        table.AddColumnField(name);
                    foreach (var name in Listed(line, "pages"))
                        table.AddPageField(name);
                    foreach (var name in Listed(line, "values"))
                        table.AddDataField(name, PivotFunction.Sum, "Sum of " + name);
                    return true;
                }
            case "report-field":
                Field(book, line).Orientation = Axis(line[2]);
                return true;
            case "report-hide" or "report-show":
                foreach (var name in line.Words.Skip(2))
                    (Field(book, line).Item(name) ?? throw new ArgumentException("no item " + name)).Visible = line.Op == "report-show";
                return true;
            case "report-page":
                Field(book, line).ChosenItem = line[2];
                return true;
            case "report-several":
                Field(book, line).MultipleItems = true;
                return true;
            case "report-item":
                (Field(book, line).Item(line[2]) ?? throw new ArgumentException("no item " + line[2])).Caption = line[3];
                return true;
            case "report-caption":
                Field(book, line).Caption = line[2];
                return true;
            case "report-dates":
                Field(book, line).FilterDates(PivotDateFilter.Between, Day(line[2]), Day(line[3]));
                return true;
            case "report-before":
                Field(book, line).FilterDates(PivotDateFilter.Before, Day(line[2]));
                return true;
            case "report-labels":
                Field(book, line).FilterLabels(PivotLabelFilter.BeginsWith, line[2]);
                return true;
            case "report-all":
                Field(book, line).ClearFilters();
                return true;
            case "report-group":
                Field(book, line).GroupDates(PivotGroupBy.Months, PivotGroupBy.Years);
                return true;
            case "report-refresh":
                Report(book, line[0]).Refresh();
                return true;
            case "report-clear":
                Report(book, line[0]).Clear();
                return true;
            case "report-remove":
                Report(book, line[0]).Remove();
                return true;
            case "report-name":
                Report(book, line[0]).Name = line[1];
                return true;
            case "slicer":
                {
                    var (left, top, width, height) = Box(line);
                    _ = book.Tables[line[0]] is { } table ? sheet.AddSlicer(table, line[1], left, top, width, height, line.Get("name"), line.Get("caption"))
                        : sheet.AddSlicer(Report(book, line[0]), line[1], left, top, width, height, line.Get("name"), line.Get("caption"));
                    return true;
                }
            case "timeline":
                {
                    var (left, top, width, height) = Box(line);
                    sheet.AddTimeline(Report(book, line[0]), line[1], left, top, width, height, line.Get("name"), line.Get("caption"));
                    return true;
                }
            case "another":
                {
                    var (left, top, width, height) = Box(line);
                    if (Period(book, line[0]) is { } period)
                        sheet.AddTimeline(period, left, top, width, height, line.Get("name"), line.Get("caption"));
                    else
                        sheet.AddSlicer(Filter(book, line[0]), left, top, width, height, line.Get("name"), line.Get("caption"));
                    return true;
                }
            case "slicer-set":
                {
                    var slicer = book.Slicer(line[0]) ?? throw new ArgumentException("no slicer " + line[0]);
                    if (line.Get("caption") is { } caption)
                        slicer.Caption = caption;
                    if (line.Flag("header") is { } header)
                        slicer.ShowHeader = header;
                    if (line.Get("columns") is { } columns)
                        slicer.Columns = Whole(columns);
                    if (line.Get("row") is { } row)
                        slicer.RowHeight = Points(row);
                    if (line.Get("column") is { } column)
                        slicer.ColumnWidth = Points(column);
                    if (line.Get("style") is { } style)
                        slicer.StyleName = style;
                    if (line.Flag("fixed") is { } held)
                        slicer.LockedPosition = held;
                    if (line.Get("name") is { } name)
                        slicer.Name = name;
                    Place(slicer.Drawing, line);
                    return true;
                }
            case "timeline-set":
                {
                    var timeline = book.Timeline(line[0]) ?? throw new ArgumentException("no timeline " + line[0]);
                    if (line.Get("caption") is { } caption)
                        timeline.Caption = caption;
                    if (line.Flag("header") is { } header)
                        timeline.ShowHeader = header;
                    if (line.Flag("label") is { } label)
                        timeline.ShowSelectionLabel = label;
                    if (line.Flag("level-shown") is { } shown)
                        timeline.ShowTimeLevel = shown;
                    if (line.Flag("bar") is { } bar)
                        timeline.ShowScrollBar = bar;
                    if (line.Get("level") is { } level)
                        timeline.Level = Enum.Parse<TimelineLevel>(level, true);
                    if (line.Get("scroll") is { } scroll)
                        timeline.ScrollPosition = Day(scroll);
                    if (line.Get("style") is { } style)
                        timeline.StyleName = style;
                    if (line.Get("name") is { } name)
                        timeline.Name = name;
                    Place(timeline.Drawing, line);
                    return true;
                }
            case "slicer-delete":
                if (book.Timeline(line[0]) is { } gone)
                    gone.Delete();
                else
                    (book.Slicer(line[0]) ?? throw new ArgumentException("no slicer " + line[0])).Delete();
                return true;
            case "filter-set":
                {
                    var filter = Filter(book, line[0]);
                    if (line.Flag("descending") is { } descending)
                        filter.SortOrder = descending ? SlicerSortOrder.Descending : SlicerSortOrder.Ascending;
                    if (line.Flag("lists") is { } lists)
                        filter.SortByLists = lists;
                    if (line.Flag("lost") is { } lost)
                        filter.ShowsLostItems = lost;
                    if (line.Get("cross") is { } cross)
                        filter.CrossFilter = cross switch { "none" => SlicerCrossFilter.None, "place" => SlicerCrossFilter.InPlace, "hidden" => SlicerCrossFilter.Hidden, _ => SlicerCrossFilter.WithDataFirst };
                    if (line.Get("name") is { } name)
                        filter.Name = name;
                    return true;
                }
            case "filter-delete":
                if (Period(book, line[0]) is { } ended)
                    ended.Delete();
                else
                    Filter(book, line[0]).Delete();
                return true;
            case "choose":
                Filter(book, line[0]).Choose([.. line.Words.Skip(1)]);
                return true;
            case "take" or "give":
                foreach (var name in line.Words.Skip(1))
                    (Filter(book, line[0]).Item(name) ?? throw new ArgumentException("no item " + name)).Chosen = line.Op == "give";
                return true;
            case "choose-all":
                if (Period(book, line[0]) is { } cleared)
                    cleared.ClearFilter();
                else
                    Filter(book, line[0]).ClearFilter();
                return true;
            case "period":
                (Period(book, line[0]) ?? throw new ArgumentException("no timeline " + line[0])).SetRange(Day(line[1]), Day(line[2]));
                return true;
            case "tie" or "untie":
                {
                    var table = Report(book, line[1]);
                    if (Period(book, line[0]) is { } period)
                    {
                        if (line.Op == "tie")
                            period.AddPivotTable(table);
                        else
                            period.RemovePivotTable(table);
                    }
                    else if (line.Op == "tie")
                        Filter(book, line[0]).AddPivotTable(table);
                    else
                        Filter(book, line[0]).RemovePivotTable(table);
                    return true;
                }
            case "slicer-style":
                book.AddSlicerStyle(line[0], line.Get("from") is { } copied ? Style(copied) : null);
                return true;
            case "timeline-style":
                book.AddTimelineStyle(line[0], line.Get("from") is { } origin ? Style(origin) : null);
                return true;
            case "style-part":
                Style(line[0]).Format(Enum.Parse<SlicerStylePart>(line[1]), line.Flag("none") == true ? null : Look(line));
                return true;
            case "style-usual":
                if (Style(line[0]).ForTimelines)
                    book.DefaultTimelineStyle = line[0];
                else
                    book.DefaultSlicerStyle = line[0];
                return true;
            case "style-gone":
                book.DeleteSlicerStyle(Style(line[0]));
                return true;
        }
        return false;

        SlicerStyle Style(string name) => book.Styles.SlicerStyle(name) ?? book.Styles.TimelineStyle(name) ?? throw new ArgumentException("no style " + name);

        Table Table(string name) => book.Tables[name] ?? throw new ArgumentException("no table " + name);
    }

    /// <summary>What a part of a style is given: fill, color, bold, italic and lines as RRGGBB and 1 or 0, size in points.</summary>
    static FormatChange Look(MakeLine line)
    {
        static StyleColor Color(string text) => StyleColor.FromRgb(0xFF000000 | uint.Parse(text, NumberStyles.HexNumber, Invariant));
        BorderEdge? edge = line.Get("lines") is { } lines ? new BorderEdge(BorderStyle.Thin, Color(lines)) : null;
        return new FormatChange
        {
            Fill = line.Get("fill") is { } fill ? CellFill.Solid(Color(fill)) : null, FontColor = line.Get("color") is { } color ? Color(color) : null, Bold = line.Flag("bold"), Italic = line.Flag("italic"),
            FontSize = line.Number_("size"), Border = edge is { } same ? new FreeSlate.Xlsx.Styles.CellBorder { Left = same, Right = same, Top = same, Bottom = same } : null,
        };
    }

    static (double Left, double Top, double? Width, double? Height) Box(MakeLine line)
    {
        var at = (line.Get("at") ?? "0,0").Split(',');
        return (Points(at[0]), Points(at[1]), line.Number_("width"), line.Number_("height"));
    }

    static void Place(SheetDrawing drawing, MakeLine line)
    {
        if (line.Number_("left") is { } left)
            drawing.Left = left;
        if (line.Number_("top") is { } top)
            drawing.Top = top;
        if (line.Number_("width") is { } width)
            drawing.Width = width;
        if (line.Number_("height") is { } height)
            drawing.Height = height;
        if (line.Flag("locked") is { } locked)
            drawing.Locked = locked;
    }

    // ---------------------------------------------------------------- Excel

    static dynamic Pivot(dynamic book, string name) => Found(book, name) ?? throw new InvalidOperationException("no report " + name);

    static dynamic? Found(dynamic book, string name)
    {
        foreach (dynamic sheet in book.Worksheets)
        {
            dynamic tables = sheet.PivotTables();
            for (var i = 1; i <= (int)tables.Count; i++)
            {
                dynamic table = tables.Item(i);
                if ((string)table.Name == name)
                    return table;
            }
        }
        return null;
    }

    static dynamic? List(dynamic book, string name)
    {
        foreach (dynamic sheet in book.Worksheets)
        {
            foreach (dynamic table in sheet.ListObjects)
            {
                if ((string)table.Name == name)
                    return table;
            }
        }
        return null;
    }

    /// <summary>A slicer or a timeline with its filter, which Excel holds as the same kinds of objects.</summary>
    static (dynamic Cache, dynamic? Slicer) Shown(object workbook, string name)
    {
        dynamic book = workbook;
        foreach (dynamic cache in book.SlicerCaches)
        {
            if ((string)cache.Name == name)
                return (cache, null);
            foreach (dynamic slicer in cache.Slicers)
            {
                if ((string)slicer.Name == name)
                    return (cache, slicer);
            }
        }
        throw new InvalidOperationException("no slicer " + name);
    }

    static readonly Dictionary<string, int> Axes = new() { ["rows"] = 1, ["columns"] = 2, ["pages"] = 3, ["away"] = 0 };

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        // Excel scrolls a timeline to its period only on the sheet in front.
        var ahead = Timed.Contains(line.Op);
        try
        {
            if (ahead)
                sheet.Activate();
            return Asked(book, sheet, line);
        }
        catch (ArgumentException e)
        {
            // A name that is taken or not there is refused as a value that is none, which .NET has an exception of its own for.
            throw new COMException(e.Message, e.HResult);
        }
        finally
        {
            if (ahead || line.Op == "copy-sheet")
                book.Worksheets[1].Activate();
        }
    }

    /// <summary>The words that may scroll a timeline.</summary>
    static readonly HashSet<string> Timed = ["timeline", "timeline-set", "another", "period", "tie", "untie", "choose-all", "report-dates", "report-before", "report-all"];

    /// <summary>The parts of styles by Excel's numbers, in the order of the engine's.</summary>
    static readonly int[] Parts = [0, 1, 28, 29, 30, 31, 32, 34, 33, 35, 36, 37, 38, 39, 40, 41, 42];

    [SupportedOSPlatform("windows")]
    static bool Asked(dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "sales":
                {
                    var first = CellRef.Parse(line[0]);
                    dynamic cells = sheet.Cells;
                    for (var r = 0; r < Sales.Length; r++)
                    {
                        var texts = Sales[r].Split('|');
                        for (var c = 0; c < texts.Length; c++)
                        {
                            if (texts[c].Length > 0)
                                cells[first.Row + r + 1, first.Column + c + 1].Value2 = r == 0 || c < 2 ? texts[c] : (object)(c == 2 ? Day(texts[c]).ToOADate() : Points(texts[c]));
                        }
                    }
                    ExcelSession.Set((object)sheet.Range[cells[first.Row + 2, first.Column + 3], cells[first.Row + Sales.Length, first.Column + 3]], "NumberFormat", "yyyy-mm-dd");
                    if (line.Get("table") is { } name)
                        sheet.ListObjects.Add(1, sheet.Range[cells[first.Row + 1, first.Column + 1], cells[first.Row + Sales.Length, first.Column + 4]], Missing, 1).Name = name;
                    return true;
                }
            case "table":
                sheet.ListObjects.Add(1, sheet.Range[line[0]], Missing, 1).Name = line[1];
                return true;
            case "table-column":
                List(book, line[0]).ListColumns(line[1]).Name = line[2];
                return true;
            case "table-name":
                List(book, line[0]).Name = line[1];
                return true;
            case "table-resize":
                {
                    dynamic table = List(book, line[0]);
                    table.Resize(table.Parent.Range[line[1]]);
                    return true;
                }
            case "table-range":
                List(book, line[0]).Unlist();
                return true;
            case "table-delete":
                List(book, line[0]).Delete();
                return true;
            case "table-filter":
                {
                    dynamic table = List(book, line[0]);
                    int field = table.ListColumns(line[1]).Index;
                    if (line.Get("top") is { } count)
                        table.Range.AutoFilter(field, count, 3);
                    else if (line.Get("like") is { } like)
                        table.Range.AutoFilter(field, like);
                    else if (line.Words.Count > 2)
                        table.Range.AutoFilter(field, line.Words.Skip(2).ToArray(), 7);
                    else
                        table.Range.AutoFilter(field);
                    return true;
                }
            case "table-show":
                List(book, line[0]).AutoFilter.ShowAllData();
                return true;
            case "table-sort":
                {
                    dynamic table = List(book, line[0]);
                    dynamic sort = table.Sort;
                    sort.SortFields.Clear();
                    sort.SortFields.Add2(table.ListColumns(line[1]).DataBodyRange, 0, line.Flag("descending") == true ? 2 : 1);
                    sort.Header = 1;
                    sort.Apply();
                    return true;
                }
            case "insert-rows":
                sheet.Rows[$"{line[0]}:{Whole(line[0]) + Whole(line[1]) - 1}"].Insert();
                return true;
            case "delete-rows":
                sheet.Rows[$"{line[0]}:{Whole(line[0]) + Whole(line[1]) - 1}"].Delete();
                return true;
            case "insert-columns" or "delete-columns":
                {
                    dynamic columns = sheet.Range[sheet.Columns[Whole(line[0])], sheet.Columns[Whole(line[0]) + Whole(line[1]) - 1]];
                    if (line.Op == "insert-columns")
                        columns.Insert();
                    else
                        columns.Delete();
                    return true;
                }
            case "copy-sheet":
                {
                    sheet.Copy(Missing, book.Worksheets[book.Worksheets.Count]);
                    book.Worksheets[book.Worksheets.Count].Name = line[0];
                    return true;
                }
            case "delete-sheet":
                book.Worksheets[line[0]].Delete();
                return true;
            case "rename-sheet":
                sheet.Name = line[0];
                return true;
            case "report":
                {
                    var from = line.Get("from") ?? "Sales";
                    dynamic cache = Found(book, from) is { } other ? other.PivotCache() : book.PivotCaches().Create(1, from, 8);
                    dynamic table = cache.CreatePivotTable(sheet.Range[line[0]], line[1], Missing, 8);
                    if (line.Flag("fit") is { } fit)
                        table.HasAutoFormat = fit;
                    foreach (var (key, axis) in new[] { ("rows", 1), ("columns", 2), ("pages", 3) })
                    {
                        foreach (var name in Listed(line, key))
                        {
                            table.PivotFields(name).Orientation = axis;
                            // Excel puts a new page field before the others.
                            if (axis == 3)
                                table.PivotFields(name).Position = (int)table.PageFields().Count;
                        }
                    }
                    foreach (var name in Listed(line, "values"))
                        table.AddDataField(table.PivotFields(name), "Sum of " + name, -4157);
                    return true;
                }
            case "report-field":
                Pivot(book, line[0]).PivotFields(line[1]).Orientation = Axes[line[2]];
                return true;
            case "report-hide" or "report-show":
                foreach (var name in line.Words.Skip(2))
                    Pivot(book, line[0]).PivotFields(line[1]).PivotItems(name).Visible = line.Op == "report-show";
                return true;
            case "report-page":
                Pivot(book, line[0]).PivotFields(line[1]).CurrentPage = line[2];
                return true;
            case "report-several":
                Pivot(book, line[0]).PivotFields(line[1]).EnableMultiplePageItems = true;
                return true;
            case "report-item":
                Pivot(book, line[0]).PivotFields(line[1]).PivotItems(line[2]).Caption = line[3];
                return true;
            case "report-caption":
                Pivot(book, line[0]).PivotFields(line[1]).Caption = line[2];
                return true;
            case "report-dates":
                Pivot(book, line[0]).PivotFields(line[1]).PivotFilters.Add2(35, Missing, line[2], line[3]);
                return true;
            case "report-before":
                Pivot(book, line[0]).PivotFields(line[1]).PivotFilters.Add2(31, Missing, line[2]);
                return true;
            case "report-labels":
                Pivot(book, line[0]).PivotFields(line[1]).PivotFilters.Add2(17, Missing, line[2]);
                return true;
            case "report-all":
                Pivot(book, line[0]).PivotFields(line[1]).ClearAllFilters();
                return true;
            case "report-group":
                Pivot(book, line[0]).PivotFields(line[1]).DataRange.Cells[1, 1].Group(true, true, Missing, new object[] { false, false, false, false, true, false, true });
                return true;
            case "report-refresh":
                Pivot(book, line[0]).PivotCache().Refresh();
                return true;
            case "report-clear":
                Pivot(book, line[0]).ClearTable();
                return true;
            case "report-remove":
                Pivot(book, line[0]).TableRange2.Clear();
                return true;
            case "report-name":
                Pivot(book, line[0]).Name = line[1];
                return true;
            case "slicer" or "timeline":
                {
                    object source = List(book, line[0]) ?? Pivot(book, line[0]);
                    var timeline = line.Op == "timeline";
                    dynamic? cache = null;
                    // The filter the source has of the field already, as the engine takes it: Excel refuses another one.
                    if (List(book, line[0]) == null)
                    {
                        foreach (dynamic known in book.SlicerCaches)
                        {
                            if ((int)known.SlicerCacheType != (timeline ? 2 : 1) || (string)known.SourceName != line[1])
                                continue;
                            foreach (dynamic table in known.PivotTables)
                            {
                                if ((string)table.Name == line[0])
                                    cache = known;
                            }
                        }
                    }
                    cache ??= book.SlicerCaches.Add2(source, line[1], Missing, timeline ? 2 : 1);
                    Show(cache, sheet, line);
                    return true;
                }
            case "another":
                Show(Shown((object)book, line[0]).Cache, sheet, line);
                return true;
            case "slicer-set" or "timeline-set":
                {
                    var (_, slicer) = Shown((object)book, line[0]);
                    if (line.Get("caption") is { } caption)
                        slicer!.Caption = caption;
                    if (line.Flag("header") is { } header)
                    {
                        if (line.Op == "slicer-set")
                            slicer!.DisplayHeader = header;
                        else
                            slicer!.TimelineViewState.ShowHeader = header;
                    }
                    if (line.Flag("label") is { } label)
                        slicer!.TimelineViewState.ShowSelectionLabel = label;
                    if (line.Flag("level-shown") is { } shown)
                        slicer!.TimelineViewState.ShowTimeLevel = shown;
                    if (line.Flag("bar") is { } bar)
                        slicer!.TimelineViewState.ShowHorizontalScrollbar = bar;
                    if (line.Get("level") is { } level)
                        slicer!.TimelineViewState.Level = level switch { "years" => 0, "quarters" => 1, "months" => 2, _ => 3 };
                    if (line.Get("columns") is { } columns)
                        slicer!.NumberOfColumns = Whole(columns);
                    if (line.Get("row") is { } row)
                        slicer!.RowHeight = Points(row);
                    if (line.Get("column") is { } column)
                        slicer!.ColumnWidth = Points(column);
                    if (line.Get("style") is { } style)
                        slicer!.Style = style;
                    if (line.Flag("fixed") is { } held)
                        slicer!.DisableMoveResizeUI = held;
                    if (line.Get("name") is { } name)
                        slicer!.Name = name;
                    if (line.Number_("left") is { } left)
                        slicer!.Left = left;
                    if (line.Number_("top") is { } top)
                        slicer!.Top = top;
                    if (line.Number_("width") is { } width)
                        slicer!.Width = width;
                    if (line.Number_("height") is { } height)
                        slicer!.Height = height;
                    if (line.Flag("locked") is { } locked)
                        slicer!.Locked = locked;
                    return true;
                }
            case "slicer-delete":
                Shown((object)book, line[0]).Slicer!.Delete();
                return true;
            case "filter-set":
                {
                    var (cache, _) = Shown((object)book, line[0]);
                    if (line.Flag("descending") is { } descending)
                        cache.SortItems = descending ? 3 : 2;
                    if (line.Flag("lists") is { } lists)
                        cache.SortUsingCustomLists = lists;
                    if (line.Flag("lost") is { } lost)
                        cache.ShowAllItems = lost;
                    if (line.Get("cross") is { } cross)
                        cache.CrossFilterType = cross switch { "none" => 1, "place" => 3, "hidden" => 4, _ => 2 };
                    if (line.Get("name") is { } name)
                        cache.Name = name;
                    return true;
                }
            case "filter-delete":
                Shown((object)book, line[0]).Cache.Delete();
                return true;
            case "choose":
                {
                    // Those wanted first, so that never none is chosen.
                    var cache = Shown((object)book, line[0]).Cache;
                    var wanted = line.Words.Skip(1).ToHashSet();
                    foreach (var chosen in new[] { true, false })
                    {
                        foreach (dynamic item in cache.SlicerItems)
                        {
                            if (wanted.Contains((string)item.Caption) == chosen && (bool)item.Selected != chosen)
                                item.Selected = chosen;
                        }
                    }
                    return true;
                }
            case "take" or "give":
                foreach (var name in line.Words.Skip(1))
                    Shown((object)book, line[0]).Cache.SlicerItems[name].Selected = line.Op == "give";
                return true;
            case "choose-all":
                {
                    var cache = Shown((object)book, line[0]).Cache;
                    if ((int)cache.SlicerCacheType == 2)
                        cache.ClearDateFilter();
                    else
                        cache.ClearManualFilter();
                    return true;
                }
            case "period":
                Shown((object)book, line[0]).Cache.TimelineState.SetFilterDateRange(Day(line[1]), Day(line[2]));
                return true;
            case "tie":
                Shown((object)book, line[0]).Cache.PivotTables.AddPivotTable(Pivot(book, line[1]));
                return true;
            case "untie":
                Shown((object)book, line[0]).Cache.PivotTables.RemovePivotTable(Pivot(book, line[1]));
                return true;
            case "slicer-style" or "timeline-style":
                {
                    dynamic style = line.Get("from") is { } from ? book.TableStyles[from].Duplicate(line[0]) : book.TableStyles.Add(line[0]);
                    if (line.Op == "slicer-style")
                        style.ShowAsAvailableSlicerStyle = true;
                    else
                        style.ShowAsAvailableTimelineStyle = true;
                    return true;
                }
            case "style-part":
                {
                    dynamic part = book.TableStyles[line[0]].TableStyleElements[Parts[(int)Enum.Parse<SlicerStylePart>(line[1])]];
                    static int Bgr(string text) => int.Parse(text[4..] + text[2..4] + text[..2], NumberStyles.HexNumber, Invariant);
                    if (line.Flag("none") == true)
                        part.Clear();
                    if (line.Get("fill") is { } fill)
                        part.Interior.Color = Bgr(fill);
                    if (line.Get("color") is { } color)
                        part.Font.Color = Bgr(color);
                    if (line.Flag("bold") is { } bold)
                        part.Font.Bold = bold;
                    if (line.Flag("italic") is { } italic)
                        part.Font.Italic = italic;
                    if (line.Get("lines") is { } lines)
                    {
                        foreach (var edge in new[] { 7, 10, 8, 9 })
                        {
                            dynamic border = part.Borders[edge];
                            border.LineStyle = 1;
                            border.Weight = 2;
                            border.Color = Bgr(lines);
                        }
                    }
                    return true;
                }
            case "style-usual":
                if (Timelines(line[0]))
                    book.DefaultTimelineStyle = line[0];
                else
                    book.DefaultSlicerStyle = line[0];
                return true;
            case "style-gone":
                book.TableStyles[line[0]].Delete();
                return true;
        }
        return false;

        bool Timelines(string name) => (bool)book.TableStyles[name].ShowAsAvailableTimelineStyle;
    }

    static void Show(dynamic cache, dynamic sheet, MakeLine line)
    {
        var (left, top, width, height) = Box(line);
        cache.Slicers.Add(sheet, Missing, line.Get("name") ?? Missing, line.Get("caption") ?? Missing, top, left, width ?? Missing, height ?? Missing);
    }

    // ---------------------------------------------------------------- what the file says

    /// <summary>
    /// What a workbook with a sheet "Sliced", which only these scripts have, says of its filters, slicers and timelines, of
    /// the filters of its tables and pivot tables, and the texts its other sheets show.
    /// </summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        const string main = "xl/workbook.xml";
        var book = MakeFacts.Xml(file, main)!;
        var sheets = Named(book, "sheets").Elements().Select(e => (Name: (string?)e.Attribute("name") ?? "", Id: (string?)e.Attribute("sheetId") ?? "", Rel: Rel(e))).ToList();
        if (!sheets.Exists(s => s.Name == "Sliced"))
            return [];
        var facts = new List<string>();
        var relations = MakeFacts.Relations(file, main);
        var ids = sheets.ToDictionary(s => s.Id, s => s.Name);
        // Pivot caches by the number their filters name them by, tables by theirs.
        var caches = new Dictionary<string, string>();
        foreach (var relation in relations.Values.Where(r => r.Type.EndsWith("/pivotCacheDefinition", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
        {
            var root = MakeFacts.Xml(file, relation.Target)!;
            if (root.Descendants().Where(e => e.Name.LocalName == "ext").Elements().FirstOrDefault(e => e.Name.LocalName == "pivotCacheDefinition")?.Attribute("pivotCacheId")?.Value is { } id)
                caches[id] = $"cache{caches.Count + 1}";
            var fields = Named(root, "cacheFields").Elements().ToList();
            facts.Add("records " + string.Join("; ", fields.Select(f => $"{(string?)f.Attribute("name")} {Named(f, "sharedItems").Elements().Count()}")));
        }
        facts.Add($"pivot caches {Named(book, "pivotCaches").Elements().Count()}, kept {Named(book, "extLst").Descendants().Count(e => e.Name.LocalName == "pivotCache")}");
        var tables = new Dictionary<string, string>();
        var said = new List<string>();
        foreach (var sheet in sheets)
        {
            var part = relations[sheet.Rel].Target;
            var root = MakeFacts.Xml(file, part)!;
            var related = MakeFacts.Relations(file, part);
            foreach (var relation in related.Values.Where(r => r.Type.EndsWith("/table", StringComparison.Ordinal)).OrderBy(r => r.Target, StringComparer.Ordinal))
            {
                var table = MakeFacts.Xml(file, relation.Target)!;
                var name = (string?)table.Attribute("displayName") ?? "";
                tables[(string?)table.Attribute("id") ?? ""] = name;
                said.Add($"{sheet.Name}: table {name} {(string?)table.Attribute("ref")} {string.Join('|', Named(table, "tableColumns").Elements().Select(c => (string?)c.Attribute("name")))} {string.Concat(table.Elements().Where(e => e.Name.LocalName == "autoFilter").Select(e => MakeFacts.Canonical(e)))}");
            }
            foreach (var relation in related.Values.Where(r => r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)))
                said.AddRange(Report(file, MakeFacts.Xml(file, relation.Target)!, MakeFacts.Relations(file, relation.Target).Values.First().Target).Select(f => $"{sheet.Name}: {f}"));
            foreach (var entry in Named(root, "extLst").Descendants().Where(e => e.Name.LocalName is "slicer" or "timelineRef"))
            {
                foreach (var shown in MakeFacts.Xml(file, related[Rel(entry)].Target)!.Elements())
                    said.Add($"{sheet.Name}: shown {MakeFacts.Canonical(shown)}");
            }
            if (sheet.Name != "Sliced" && !sheet.Name.StartsWith("Copy", StringComparison.Ordinal))
                said.AddRange(Texts(file, relations, root).Select(f => $"{sheet.Name}: {f}"));
        }
        foreach (var entry in Named(book, "extLst").Descendants().Where(e => e.Name.LocalName is "slicerCache" or "timelineCacheRef"))
        {
            var cache = new XElement(MakeFacts.Xml(file, relations[Rel(entry)].Target)!);
            foreach (var attribute in cache.DescendantsAndSelf().Attributes().ToList())
            {
                // The numbers filters of pivot tables get follow what was there before.
                if (attribute.Name.LocalName == "id" && attribute.Parent!.Name.LocalName == "timelinePivotFilter")
                {
                    attribute.Remove();
                    continue;
                }
                attribute.Value = attribute.Name.LocalName switch
                {
                    "tabId" => ids.GetValueOrDefault(attribute.Value, "?"),
                    "tableId" => tables.GetValueOrDefault(attribute.Value, "?"),
                    "pivotCacheId" => caches.GetValueOrDefault(attribute.Value, "?"),
                    _ => attribute.Value,
                };
            }
            facts.Add("filter " + MakeFacts.Canonical(cache));
        }
        facts.AddRange(Styles(MakeFacts.Xml(file, "xl/styles.xml")!));
        facts.AddRange(said);
        return facts;
    }

    /// <summary>The styles for slicers and timelines: the formats of their parts, and what new ones get.</summary>
    static IEnumerable<string> Styles(XElement root)
    {
        static List<XElement> Formats(IEnumerable<XElement> lists) => [.. lists.Where(e => e.Name.LocalName == "dxfs").Elements()];
        var general = Formats(root.Elements());
        var tables = Named(root, "tableStyles").Elements().ToList();
        var extensions = Named(root, "extLst").Elements().Elements().ToList();
        foreach (var kind in new[] { "slicerStyle", "timelineStyle" })
        {
            // Excel writes the lists also where they are empty.
            var list = extensions.Find(e => e.Name.LocalName == kind + "s");
            yield return $"{kind}s {(list == null ? (kind == "slicerStyle" ? "defaultSlicerStyle=SlicerStyleLight1" : "defaultTimelineStyle=TimeSlicerStyleLight1") : string.Join(' ', list.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $"{a.Name.LocalName}={a.Value}")))}";
            if (list == null)
                continue;
            var own = Formats(extensions.Where(e => e.Name.Namespace == list.Name.Namespace));
            foreach (var style in list.Elements())
            {
                var name = (string?)style.Attribute("name");
                var table = tables.Find(t => (string?)t.Attribute("name") == name);
                yield return $"{kind} {name}: {string.Join(' ', table?.Attributes().Where(a => a.Name.LocalName is not ("name" or "uid")).Select(a => $"{a.Name.LocalName}={a.Value}") ?? ["no table style"])}";
                foreach (var part in (table?.Elements().Select(e => (Element: e, Among: general)) ?? []).Concat(style.Descendants().Where(e => e.Name.LocalName == kind + "Element").Select(e => (Element: e, Among: own))))
                    yield return $"{kind} {name}: {(string?)part.Element.Attribute("type")} {(Whole((string?)part.Element.Attribute("dxfId") ?? "-1") is >= 0 and var id && id < part.Among.Count ? MakeFacts.Canonical(Plain(part.Among[id])) : "?")}";
            }
        }
    }

    /// <summary>A format without what says nothing: bold and italic that are off, lines without a style, and the pattern of a plain fill, whose color is that of its ground.</summary>
    static XElement Plain(XElement format)
    {
        var plain = new XElement(format);
        foreach (var fill in plain.Descendants().Where(e => e.Name.LocalName == "patternFill" && (string?)e.Attribute("patternType") is null or "solid").ToList())
        {
            fill.SetAttributeValue("patternType", null);
            if (Named(fill, "bgColor").Any())
                Named(fill, "fgColor").Remove();
        }
        plain.Descendants().Where(e => e.Name.LocalName is "b" or "i" && (string?)e.Attribute("val") is "0" or "false").Remove();
        plain.Descendants().Where(e => e.Parent!.Name.LocalName == "border" && e.Attribute("style") == null).Remove();
        plain.Elements().Where(e => e.Name.LocalName is "border" or "font" && !e.HasElements).Remove();
        return plain;
    }

    static IEnumerable<XElement> Named(XElement root, string name) => root.Elements().Where(e => e.Name.LocalName == name);

    static string Rel(XElement element) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value ?? "";

    /// <summary>Which items a pivot table hides, field by field, and what else keeps records from it.</summary>
    static IEnumerable<string> Report(ZipArchive file, XElement table, string cachePart)
    {
        var name = (string?)table.Attribute("name");
        yield return $"report {name} {(string?)Named(table, "location").First().Attribute("ref")} least {(string?)table.Attribute("minRefreshableVersion")}";
        var sources = Named(MakeFacts.Xml(file, cachePart)!, "cacheFields").Elements().ToList();
        var index = 0;
        foreach (var field in Named(table, "pivotFields").Elements())
        {
            var source = index < sources.Count ? (string?)sources[index].Attribute("name") : "?";
            index++;
            var items = Named(field, "items").Elements().ToList();
            if (items.Count == 0 && field.Attribute("axis") == null && field.Attribute("name") == null)
                continue;
            static bool On(XElement e, string key) => (string?)e.Attribute(key) is "1" or "true";
            yield return $"report {name} field {source}{(field.Attribute("name") is { } caption ? $" as {caption.Value}" : "")} {(string?)field.Attribute("axis") ?? "away"}{(On(field, "multipleItemSelectionAllowed") ? " several" : "")}: "
                + string.Join(" ", items.Select(i => (string?)i.Attribute("t") is { } kind ? $"({kind})" : $"{(string?)i.Attribute("x") ?? "0"}{(On(i, "h") ? "h" : "")}{(On(i, "m") ? "m" : "")}{(On(i, "f") ? "f" : "")}{(i.Attribute("n") is { } n ? "=" + n.Value : "")}"));
        }
        foreach (var part in new[] { "pageFields", "filters" })
        {
            foreach (var element in Named(table, part).Elements())
            {
                var said = new XElement(element);
                said.SetAttributeValue("id", null);
                yield return $"report {name} {MakeFacts.Canonical(said)}";
            }
        }
    }

    /// <summary>The values of a sheet's cells, row by row.</summary>
    static IEnumerable<string> Texts(ZipArchive file, Dictionary<string, MakeFacts.Relation> relations, XElement sheet)
    {
        var shared = relations.Values.FirstOrDefault(r => r.Type.EndsWith("/sharedStrings", StringComparison.Ordinal)).Target is { } part
            ? MakeFacts.Xml(file, part)!.Elements().Select(e => string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value))).ToList() : [];
        foreach (var row in Named(sheet, "sheetData").Elements())
        {
            var cells = row.Elements().Select(c => (At: (string?)c.Attribute("r"), Text: (string?)c.Attribute("t") == "s" ? shared[Whole(Named(c, "v").First().Value)] : string.Concat(c.Descendants().Where(e => e.Name.LocalName is "v" or "t").Select(e => e.Value))))
                .Where(c => c.Text.Length > 0).Select(c => $"{c.At}={c.Text}").ToList();
            if (cells.Count > 0)
                yield return "says " + string.Join(" ", cells);
        }
    }
}
