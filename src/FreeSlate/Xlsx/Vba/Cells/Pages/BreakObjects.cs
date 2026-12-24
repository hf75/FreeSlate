using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Where the pages of a sheet begin: the rows and columns set by hand and those that find no place on the page before.</summary>
static class PageBreaks
{
    public const int Manual = -4135, Automatic = -4105, None = -4142;

    public static IReadOnlyList<int> Set(Worksheet sheet, bool rows) => rows ? sheet.RowBreaks : sheet.ColumnBreaks;

    /// <summary>The rows, or the columns, that begin a page, but for the first of what prints.</summary>
    public static List<int> All(Worksheet sheet, bool rows)
    {
        var (areas, found) = (sheet.PrintArea, new SortedSet<int>(Set(sheet, rows)));
        var pages = sheet.PageRanges();
        foreach (var page in pages)
        {
            var within = areas.Count == 0 ? pages : [.. areas.Where(a => a.Intersects(page))];
            if (rows ? within.Any(a => a.Row < page.Row) : within.Any(a => a.Column < page.Column))
                found.Add(rows ? page.Row : page.Column);
        }
        return [.. found];
    }

    public static void Put(Worksheet sheet, bool rows, int at)
    {
        if (rows)
            sheet.AddRowBreak(at);
        else
            sheet.AddColumnBreak(at);
    }

    public static void Remove(Worksheet sheet, bool rows, int at)
    {
        if (!Set(sheet, rows).Contains(at))
            return;
        if (rows)
            sheet.RemoveRowBreak(at);
        else
            sheet.RemoveColumnBreak(at);
    }

    /// <summary>What rows, columns or cells say of breaks before them, as Range.PageBreak has it: only whole rows and columns have one (measured: that of a cell raises error 1004).</summary>
    public static VbaValue Of(RangeObject cells)
    {
        if (cells.Areas is not [var area] || !area.IsWholeRows && !area.IsWholeColumns)
            throw ExcelErrors.CannotGet("PageBreak", "Range");
        var (rows, at) = area.IsWholeRows ? (true, area.Row) : (false, area.Column);
        return Set(cells.Sheet, rows).Contains(at) ? Manual : cells.Excel.BreaksOf(cells.Sheet, rows).Contains(at) ? Automatic : None;
    }

    /// <summary>Begins a page with rows, columns, or at a cell with both, or takes the breaks there away; those of all cells for the whole sheet (measured).</summary>
    public static void Give(RangeObject cells, VbaValue value)
    {
        var sheet = cells.Sheet;
        var isPut = value.ToInt32() switch { Manual => true, None or Automatic => false, _ => throw ExcelErrors.CannotSet("PageBreak", "Range") };
        foreach (var area in cells.Areas)
        {
            if (!isPut && area.IsWholeRows && area.IsWholeColumns)
            {
                sheet.ClearPageBreaks();
                continue;
            }
            foreach (var rows in new[] { true, false })
            {
                if (rows ? area.IsWholeColumns : area.IsWholeRows)
                    continue;
                var at = rows ? area.Row : area.Column;
                if (!isPut)
                    Remove(sheet, rows, at);
                else if (at > 0)
                    Put(sheet, rows, at);
            }
        }
    }
}

/// <summary>The places where pages end below each other (HPageBreaks) or beside each other (VPageBreaks).</summary>
sealed class PageBreaksObject(Worksheet sheet, bool rows) : SheetPart(sheet)
{
    public static readonly VbaType DescribedRows = VbaType.Of<PageBreaksObject>("HPageBreaks", Describe), DescribedColumns = VbaType.Of<PageBreaksObject>("VPageBreaks", Describe);

    static void Describe(VbaTypeBuilder<PageBreaksObject> t)
    {
        t.Collection("Object", o => o.All.Count, (o, index) => index.ToInt32() is >= 1 and var number && number <= o.All.Count ? new PageBreakObject(o.Sheet, o.IsOfRows, o.All[number - 1]) : throw ExcelErrors.OutOfRange());
        // The page begins above, or left of, the first of the cells; before the first row or column there is none (measured).
        t.Method("Add(Before As Object) As Object", (o, a) =>
        {
            var cells = a.Range(0);
            var at = o.IsOfRows ? cells.Area.Row : cells.Area.Column;
            if (at == 0 || !ReferenceEquals(cells.Sheet, o.Sheet))
                throw ExcelErrors.MethodFailed("Add", o.Type.Name);
            PageBreaks.Put(o.Sheet, o.IsOfRows, at);
            return new PageBreakObject(o.Sheet, o.IsOfRows, at);
        });
        t.Inherits(Shared);
    }

    bool IsOfRows => rows;

    IReadOnlyList<int> All => Excel.BreaksOf(Sheet, rows);

    public override VbaType Type => rows ? DescribedRows : DescribedColumns;

    public override object Identity => (OriginSheet, rows ? "HPageBreaks" : "VPageBreaks");
}

/// <summary>What several sheets at once have for their breaks: a list that stays empty, and to which nothing is added.</summary>
sealed class NoPageBreaksObject(SheetsObject sheets, bool rows) : BookPart(sheets.Book)
{
    public static readonly VbaType DescribedRows = VbaType.Of<NoPageBreaksObject>("HPageBreaks", Describe), DescribedColumns = VbaType.Of<NoPageBreaksObject>("VPageBreaks", Describe);

    static void Describe(VbaTypeBuilder<NoPageBreaksObject> t)
    {
        t.Collection("Object", _ => 0, (_, _) => throw ExcelErrors.OutOfRange());
        t.Method("Add(Before As Object) As Object", (o, _) => throw ExcelErrors.MethodFailed("Add", o.Type.Name));
        t.Inherits(Shared);
    }

    public override VbaType Type => rows ? DescribedRows : DescribedColumns;

    public override VbaObject? Parent => sheets;
}

/// <summary>One of these places; it goes along with the cells behind it.</summary>
sealed class PageBreakObject : SheetPart
{
    public static readonly VbaType DescribedRow = VbaType.Of<PageBreakObject>("HPageBreak", Describe), DescribedColumn = VbaType.Of<PageBreakObject>("VPageBreak", Describe);

    readonly bool rows;
    RangeObject behind;

    public PageBreakObject(Worksheet sheet, bool rows, int at) : base(sheet) => (this.rows, behind) = (rows, First(sheet, rows, at));

    static RangeObject First(Worksheet sheet, bool rows, int at) => new(sheet, rows ? new RangeRef(at, 0, at, 0) : new RangeRef(0, at, 0, at));

    static void Describe(VbaTypeBuilder<PageBreakObject> t)
    {
        t.Get("Location As Range", o => o.behind);
        // One set by hand moves; where a page is full there is nothing to move, but one is set by hand then.
        t.Set("Location As Range", (o, _, value) =>
        {
            if (value.AsObject is not RangeObject cells || !ReferenceEquals(cells.Sheet, o.Sheet) || (o.rows ? cells.Area.Row : cells.Area.Column) is var at && at == 0)
                throw ExcelErrors.CannotSet("Location", o.Type.Name);
            PageBreaks.Remove(o.Sheet, o.rows, o.At);
            PageBreaks.Put(o.Sheet, o.rows, at);
            o.behind = First(o.Sheet, o.rows, at);
        });
        t.Property("Type As XlPageBreak", o => o.IsAutomatic ? PageBreaks.Automatic : PageBreaks.Manual, (o, value) =>
        {
            switch (value.ToInt32())
            {
                case PageBreaks.Manual:
                    PageBreaks.Put(o.Sheet, o.rows, o.At);
                    break;
                case PageBreaks.Automatic or PageBreaks.None:
                    PageBreaks.Remove(o.Sheet, o.rows, o.At);
                    break;
                default:
                    throw ExcelErrors.CannotSet("Type", o.Type.Name);
            }
        });
        // One across the whole sheet, or only across what prints of it.
        t.Get("Extent As XlPageBreakExtent", o => o.Sheet.PrintArea.Count == 0 ? 1 : 2);
        t.Method("Delete", o => PageBreaks.Remove(o.Sheet, o.rows, o.At));
        t.Method("DragOff(Direction As XlDirection, RegionIndex As Long)", (o, _) => PageBreaks.Remove(o.Sheet, o.rows, o.At));
        t.Inherits(Shared);
    }

    int At => rows ? behind.Area.Row : behind.Area.Column;

    /// <summary>Whether it stands where a page is full; one that was deleted still says it was set by hand (measured).</summary>
    bool IsAutomatic => !PageBreaks.Set(Sheet, rows).Contains(At) && Excel.BreaksOf(Sheet, rows).Contains(At);

    public override VbaType Type => rows ? DescribedRow : DescribedColumn;

    public override object Identity => (OriginSheet, rows, behind.Exists ? At : -1);
}
