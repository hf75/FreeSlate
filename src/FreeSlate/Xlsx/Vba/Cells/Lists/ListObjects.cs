using FreeSlate.Vba;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The tables of a sheet.</summary>
sealed class ListObjectsObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListObjectsObject>("ListObjects", t =>
    {
        t.Collection("ListObject", o => o.All.Count, (o, index) => new ListObjectObject(o.Find(index)));
        t.Method("Add([SourceType As XlListObjectSourceType = 1], [Source], [LinkSource], [XlListObjectHasHeaders As XlYesNoGuess = 0], [Destination], [TableStyleName]) As ListObject", (o, a) => o.AddAsync(a));
        t.Method("_Add([SourceType As XlListObjectSourceType = 1], [Source], [LinkSource], [XlListObjectHasHeaders As XlYesNoGuess = 0], [Destination]) As ListObject", (o, a) => o.AddAsync(a));
        t.Inherits(Shared);
    });

    List<Table> All => [.. Sheet.Tables];

    Table Find(VbaValue index)
    {
        var all = All;
        if (index.IsText)
        {
            var name = index.ToText();
            return all.Find(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase)) ?? all.Find(t => string.Equals(t.Title, name, StringComparison.OrdinalIgnoreCase)) ?? throw ExcelErrors.OutOfRange();
        }
        return index.ToInt32() is >= 1 and var number && number <= all.Count ? all[number - 1] : throw ExcelErrors.OutOfRange();
    }

    /// <summary>Makes a table of cells: those given, or those around the active cell.</summary>
    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        switch (a.Whole(0, 1))
        {
            case 1:
                break;
            case 0:
            case 3:
                return MakeOfQuery(a);
            case 2:
                throw ExcelErrors.NotDone("Tables of XML data");
            case 4:
                throw ExcelErrors.NotDone("Tables of the data model");
            default:
                throw ExcelErrors.MethodFailed("Add", "ListObjects");
        }
        var cells = a.RangeOrNull(1);
        if (cells is { HasSeveral: true } || cells != null && cells.Sheet != Sheet)
            throw ExcelErrors.MethodFailed("Add", "ListObjects");
        var area = cells?.Area ?? Sheet.CurrentRegion(Sheet.ActiveCell.Row, Sheet.ActiveCell.Column);
        if (area.IsSingleCell && cells != null)
            area = Sheet.CurrentRegion(area.Row, area.Column);
        var headers = a.Whole(3, 0) switch { 1 => true, 2 => false, 0 => Sorter.Headed(Sheet, area), _ => throw ExcelErrors.Invalid() };
        var style = a.Has(5) ? TableStyleObject.Named(Book, a[5]) : null;
        var table = Sheet.AddTable(area, null, headers);
        if (a.Has(5))
            table.StyleName = style;
        await Excel.SeemsSelectedAsync(Sheet, table.Range);
        // Nothing is told of a calculation (measured).
        Excel.Pend(Book);
        return new ListObjectObject(table);
    }

    /// <summary>The table of a query, which waits for its first refresh: of the text of a connection, or of a connection of the workbook.</summary>
    VbaValue MakeOfQuery(VbaArguments a)
    {
        var place = a.RangeOrNull(4) ?? new RangeObject(Sheet, new RangeRef(Sheet.ActiveCell));
        if (!a.Has(1) || place.Sheet != Sheet)
            throw ExcelErrors.MethodFailed("Add", "ListObjects");
        var table = QueryTablesObject.MakeTable(Sheet, a[1], place.Area.First);
        if (a.Has(5))
            table.StyleName = TableStyleObject.Named(Book, a[5]);
        Excel.Pend(Book);
        return new ListObjectObject(table);
    }

    public override VbaType Type => Described;
}

/// <summary>A table.</summary>
sealed class ListObjectObject(Table table) : SheetPart(table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListObjectObject>("ListObject", t =>
    {
        t.Get("Name As String", o => o.Own.Title);
        t.Let("Name As String", (o, _, value) => o.Rename(value.ToText()));
        t.Get("DisplayName As String", o => o.Own.Name);
        t.Let("DisplayName As String", (o, _, value) =>
        {
            o.Own.Name = value.ToText();
            return o.Excel.Affected(o.Book);
        });
        t.Get("_Default As String", o => o.Own.Title);
        t.Default("_Default");
        t.Property("Comment As String", o => o.Own.Comment ?? "", (o, value) => o.Own.Comment = value.ToText());
        t.Property("AlternativeText As String", o => o.Own.AlternativeText ?? "", (o, value) => o.Own.AlternativeText = value.ToText());
        t.Property("Summary As String", o => o.Own.AlternativeSummary ?? "", (o, value) => o.Own.AlternativeSummary = value.ToText());
        t.Get("Active As Boolean", o => o.Excel.ActiveSheet == o.Own.Sheet && o.Own.Range.Contains(o.Own.Sheet.ActiveCell.Row, o.Own.Sheet.ActiveCell.Column));
        // Cells, a query, a map of XML.
        t.Get("SourceType As XlListObjectSourceType", o => o.Query != null ? 3 : o.Map != null ? 2 : 1);
        t.Get("DisplayRightToLeft As Boolean", _ => false);

        t.Get("Range As Range", o => o.At(o.Own.Range));
        t.Get("DataBodyRange As Range", o => o.Own.IsEmpty ? VbaValue.Nothing : o.At(o.Own.DataRange));
        t.Get("HeaderRowRange As Range", o => o.Own.HeaderRows == 0 ? VbaValue.Nothing : o.At(o.Own.Range with { LastRow = o.Own.Range.Row }));
        t.Get("TotalsRowRange As Range", o => o.Own.TotalsRows == 0 ? VbaValue.Nothing : o.At(o.Own.Range with { Row = o.Own.Range.LastRow }));
        t.Get("InsertRowRange As Range", o => o.Own.IsEmpty ? o.At(o.Own.DataRange) : VbaValue.Nothing);
        t.Get("ListColumns As ListColumns", o => new ListColumnsObject(o.Own));
        t.Get("ListRows As ListRows", o => new ListRowsObject(o.Own));
        t.Method("Resize(Range As Range)", (o, a) =>
        {
            var to = a.Range(0);
            if (to.HasSeveral || to.Sheet != o.Own.Sheet)
                throw ExcelErrors.Failed();
            return o.ResizeAsync(to.Area);
        });
        t.Method("Delete", (o, _) =>
        {
            o.Own.Delete();
            return o.Excel.Affected(o.Book);
        });
        t.Method("Unlist", (o, _) =>
        {
            o.Own.ConvertToRange();
            return o.Excel.Affected(o.Book);
        });

        t.Get("ShowTotals As Boolean", o => o.Own.ShowTotals);
        t.Let("ShowTotals As Boolean", (o, _, value) => o.ShowTotalsAsync(value.ToBoolean()));
        t.Get("ShowHeaders As Boolean", o => o.Own.ShowHeaders);
        t.Let("ShowHeaders As Boolean", (o, _, value) => o.ShowHeadersAsync(value.ToBoolean()));
        t.Get("ShowAutoFilter As Boolean", o => o.Own.AutoFilterRange != null);
        t.Let("ShowAutoFilter As Boolean", (o, _, value) =>
        {
            if (value.ToBoolean())
                o.Own.AutoFilter();
            else
                o.Own.RemoveAutoFilter();
            return o.Excel.Affected(o.Book);
        });
        t.Property("ShowAutoFilterDropDown As Boolean", o => o.Own.AutoFilterRange != null && Enumerable.Range(1, o.Own.Columns.Count).All(o.Own.ShowsFilterButton), (o, value) =>
        {
            if (o.Own.AutoFilterRange == null)
                throw ExcelErrors.CannotSet("ShowAutoFilterDropDown", "ListObject");
            for (var field = 1; field <= o.Own.Columns.Count; field++)
                o.Own.ShowFilterButton(field, value.ToBoolean());
        });
        t.Get("AutoFilter As AutoFilter", o => o.Own.AutoFilterRange == null ? VbaValue.Nothing : new AutoFilterObject(o.Own.Sheet, o.Own));
        t.Get("_AutoFilter As AutoFilter", o => o.Own.AutoFilterRange == null ? VbaValue.Nothing : new AutoFilterObject(o.Own.Sheet, o.Own));
        t.Hide("_AutoFilter");
        t.Get("Sort As Sort", o => new SortObject(o.Excel.SortOf(o.Own)));
        t.Get("_Sort As Sort", o => new SortObject(o.Excel.SortOf(o.Own)));
        t.Hide("_Sort");

        // Without a style it reads as a text of one sign, the one with the number 0 (measured).
        t.Property("TableStyle", o => o.Own.StyleName is { } style ? new TableStyleObject(o.Book, style) : "\0", (o, value) => o.Own.StyleName = TableStyleObject.Named(o.Book, value));
        t.Property("ShowTableStyleFirstColumn As Boolean", o => o.Own.ShowFirstColumn, (o, value) => o.Own.ShowFirstColumn = value.ToBoolean());
        t.Property("ShowTableStyleLastColumn As Boolean", o => o.Own.ShowLastColumn, (o, value) => o.Own.ShowLastColumn = value.ToBoolean());
        t.Property("ShowTableStyleRowStripes As Boolean", o => o.Own.ShowRowStripes, (o, value) => o.Own.ShowRowStripes = value.ToBoolean());
        t.Property("ShowTableStyleColumnStripes As Boolean", o => o.Own.ShowColumnStripes, (o, value) => o.Own.ShowColumnStripes = value.ToBoolean());

        t.Get("Slicers As Slicers", o => new SlicersObject(o.Book, null, null, o.Own));

        // Tables of cells have nothing behind them.
        t.Get("QueryTable As QueryTable", o => o.Query is { } query ? new QueryTableObject(query) : throw ExcelErrors.Failed());
        t.Get("SharePointURL As String", _ => throw ExcelErrors.Failed());
        t.Get("TableObject As TableObject", _ => throw ExcelErrors.Failed());
        t.Get("XmlMap As XmlMap", o => o.Map is { } map ? new XmlMapObject(o.Book, map) : VbaValue.Nothing);
        t.Method("Refresh", (_, _) => throw ExcelErrors.MethodFailed("Refresh", "ListObject"));
        t.Method("Unlink", o => { _ = o.Own; });
        t.Method("UpdateChanges([iConflictType As XlListConflict = 0])", (_, _) => throw ExcelErrors.MethodFailed("UpdateChanges", "ListObject"));
        t.Refused("Publish, ExportToVisio", "SharePoint and Visio are none of a workbook's");
        t.Inherits(Shared);
    });

    /// <summary>The table, as long as there is one.</summary>
    /// <exception cref="VbaException">Error 1004: it was deleted or made a plain range.</exception>
    public Table Own => Book.Tables.Contains(table) ? table : throw ExcelErrors.Failed();

    RangeObject At(RangeRef area) => new(Own.Sheet, area);

    /// <summary>What fills the table from outside; null for one of cells.</summary>
    Queries.QueryTable? Query => Own is var own ? own.Sheet.QueryTables.FirstOrDefault(q => ReferenceEquals(q.Table, own)) : null;

    /// <summary>The map of XML its columns belong to; null for a table without one.</summary>
    XmlMap? Map => Own is var own && own.Sheet.Workbook.XmlMaps.Count > 0 ? own.Sheet.Workbook.XmlMaps.FirstOrDefault(m => m.Bindings.Any(b => b.Table?.Name == own.Name)) : null;

    /// <summary>A name gives formulas another word for the table; a text that is no name is kept as the table's title alone (measured).</summary>
    ValueTask Rename(string name)
    {
        if (Own.Name.Equals(name, StringComparison.OrdinalIgnoreCase) || Formulas.FormulaParser.IsName(name, Book.Culture))
        {
            Own.Name = name;
            return Excel.Affected(Book);
        }
        if (name.Length is 0 or > 255)
            throw ExcelErrors.Failed();
        Own.Title = name;
        return default;
    }

    /// <summary>Procedures are told of the row, then of its first cell, which gets a label, and of its last, which gets a total (measured).</summary>
    /// <summary>Gives the table another size. Told are the headers it writes, one by one, and then all of it; nothing where it stays as it was (measured: 38-xmlexport, "Sizes_Of_Tables").</summary>
    async ValueTask ResizeAsync(RangeRef to)
    {
        var (sheet, before) = (Own.Sheet, Own.Range);
        var headers = Enumerable.Range(to.Column, Own.HeaderRows * to.Columns).ToDictionary(c => c, c => sheet[to.Row, c]);
        Own.Resize(to);
        if (Own.Range == before)
            return;
        var written = headers.Where(h => sheet[to.Row, h.Key] != h.Value).Select(h => (sheet, new[] { new RangeRef(to.Row, h.Key, to.Row, h.Key) }));
        await Excel.PlacedAsync([.. written, (sheet, [Own.Range])]);
    }

    /// <summary>Shows the row of headers or takes it away: the cells it stands in are told both times (measured).</summary>
    async ValueTask ShowHeadersAsync(bool shown)
    {
        if (Own.ShowHeaders == shown)
            return;
        var before = Own.Range;
        Own.ShowHeaders = shown;
        var row = shown ? Own.Range : before;
        await Excel.Altered(Own.Sheet, row with { LastRow = row.Row });
    }

    async ValueTask ShowTotalsAsync(bool shown)
    {
        if (Own.ShowTotals == shown)
            return;
        var sheet = Own.Sheet;
        if (!shown)
        {
            var gone = Own.Range with { Row = Own.Range.LastRow };
            Own.ShowTotals = false;
            await Excel.Altered(sheet, gone);
            return;
        }
        Own.ShowTotals = true;
        var row = Own.Range with { Row = Own.Range.LastRow };
        var told = new List<(Worksheet, RangeRef[])> { (sheet, [row]) };
        if (!sheet[row.Row, row.Column].IsEmpty)
            told.Add((sheet, [new RangeRef(row.First)]));
        if (row.Columns > 1 && sheet.HasFormula(row.Row, row.LastColumn))
            told.Add((sheet, [new RangeRef(row.Last)]));
        await Excel.PlacedAsync([.. told]);
    }

    public override VbaType Type => Described;

    public override object Identity => table;
}

/// <summary>The columns of a table.</summary>
sealed class ListColumnsObject(Table table) : SheetPart(table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListColumnsObject>("ListColumns", t =>
    {
        t.Collection("ListColumn", o => o.Own.Columns.Count, (o, index) => new ListColumnObject(o.Find(index)));
        t.Method("Add([Position]) As ListColumn", async (o, a) =>
        {
            if (a.Has(0) && (a[0].IsText || a[0].ToInt32() < 1 || a[0].ToInt32() > o.Own.Columns.Count + 1))
                throw ExcelErrors.OutOfRange();
            var column = o.Own.AddColumn(a.Has(0) ? a[0].ToInt32() - 1 : null);
            var cells = column.Range;
            await o.Excel.PlacedAsync(o.Own.HeaderRows > 0 ? [(o.Own.Sheet, [cells]), (o.Own.Sheet, [new RangeRef(cells.First)])] : [(o.Own.Sheet, [cells])]);
            return new ListColumnObject(column);
        });
        t.Inherits(Shared);
    });

    Table Own => new ListObjectObject(table).Own;

    TableColumn Find(VbaValue index)
    {
        var columns = Own.Columns;
        var place = index.IsText ? Own.ColumnIndex(index.ToText()) : index.ToInt32() - 1;
        return place >= 0 && place < columns.Count ? columns[place] : throw ExcelErrors.OutOfRange();
    }

    public override VbaType Type => Described;

    public override object Identity => (table, "ListColumns");

    public override VbaObject? Parent => new ListObjectObject(Own);
}

/// <summary>A column of a table.</summary>
sealed class ListColumnObject(TableColumn column) : SheetPart(column.Table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListColumnObject>("ListColumn", t =>
    {
        t.Get("Name As String", o => o.Own.Name);
        t.Let("Name As String", (o, _, value) => o.RenameAsync(value.ToText()));
        t.Get("_Default As String", o => o.Own.Name);
        t.Default("_Default");
        t.Get("Index As Long", o => o.Own.Index + 1);
        t.Get("XPath As XPath", o => new XPathObject(o.Own.Table.Sheet, o.Own.DataRange.First, o));
        t.Get("Range As Range", o => new RangeObject(o.Own.Table.Sheet, o.Own.Range));
        t.Get("DataBodyRange As Range", o => o.Own.Table.IsEmpty ? VbaValue.Nothing : new RangeObject(o.Own.Table.Sheet, o.Own.DataRange));
        t.Get("Total As Range", o => o.Own.Table.TotalsRows == 0 ? VbaValue.Nothing : new RangeObject(o.Own.Table.Sheet, o.Own.Range with { Row = o.Own.Range.LastRow }));
        t.Get("TotalsCalculation As XlTotalsCalculation", o => (int)o.Own.TotalsFunction);
        t.Let("TotalsCalculation As XlTotalsCalculation", (o, _, value) =>
        {
            var function = value.ToInt32() is >= 0 and <= 9 and var number ? (TotalsFunction)number : throw ExcelErrors.CannotSet("TotalsCalculation", "ListColumn");
            // A formula of one's own is nothing but 0 at first (measured).
            if (function == TotalsFunction.Custom)
                o.Own.TotalsFormula = "0";
            else
                o.Own.TotalsFunction = function;
            return o.Excel.Affected(o.Book);
        });
        t.Method("Delete", async (o, _) =>
        {
            var (sheet, cells) = (o.Own.Table.Sheet, o.Own.Range);
            o.Own.Delete();
            await o.Excel.Altered(sheet, cells);
        });
        t.Get("ListDataFormat As ListDataFormat", o => new ListDataFormatObject(o));
        t.Hide("ListDataFormat");
        t.Get("SharePointFormula As String", _ => "");
        t.Hide("SharePointFormula");
        t.Inherits(Shared);
    });

    /// <summary>The column, as long as the table has it.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted, or its table.</exception>
    public TableColumn Own => Book.Tables.Contains(column.Table) && column.Table.Columns.Contains(column) ? column : throw ExcelErrors.Deleted();

    /// <summary>Gives the column another name: what the header cell is given does the same. A name another column has, and none at all, change nothing there or give Excel's own (measured).</summary>
    async ValueTask RenameAsync(string name)
    {
        var (table, own) = (Own.Table, Own);
        if (table.ColumnIndex(name) is >= 0 and var other && other != own.Index)
            return;
        if (table.HeaderRows == 0)
        {
            own.Name = name.Length > 0 ? name : own.Name;
            await Excel.Affected(Book);
            return;
        }
        var cell = new RangeRef(own.Range.First);
        if (name.Length > 0)
            own.Name = name;
        else
            table.Sheet.ClearCells(cell, CellClear.Contents);
        await Excel.Changed(table.Sheet, cell);
    }

    public override VbaType Type => Described;

    public override object Identity => column;

    public override VbaObject? Parent => new ListObjectObject(Own.Table);
}

/// <summary>What a SharePoint list says of the kind of a column's values: nothing for tables of a workbook (measured: the kind is 0).</summary>
sealed class ListDataFormatObject(ListColumnObject column) : SheetPart(column.Own.Table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListDataFormatObject>("ListDataFormat", t =>
    {
        t.Get("_Default As XlListDataType", _ => 0);
        t.Get("Type As XlListDataType", _ => 0);
        t.Default("_Default");
        foreach (var name in new[] { "Choices", "DefaultValue", "MaxNumber", "MinNumber" })
            t.Get(name, _ => VbaValue.Null);
        foreach (var name in new[] { "IsPercent As Boolean", "Required As Boolean", "ReadOnly As Boolean", "AllowFillIn As Boolean" })
            t.Get(name, _ => false);
        t.Get("DecimalPlaces As Long", _ => -4105);
        t.Get("lcid As Long", _ => 0);
        t.Get("MaxCharacters As Long", _ => -1);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => column;
}

/// <summary>The rows of a table's data.</summary>
sealed class ListRowsObject(Table table) : SheetPart(table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListRowsObject>("ListRows", t =>
    {
        t.Collection("ListRow", o => o.Count, (o, index) => (!index.IsText || int.TryParse(index.ToText(), out _)) && index.ToInt32() is >= 1 and var number && number <= o.Count ? o.Row(number - 1) : throw ExcelErrors.OutOfRange());
        t.Method("Add([Position], [AlwaysInsert]) As ListRow", (o, a) => o.AddAsync(a));
        t.Method("_Add([Position]) As ListRow", (o, a) => o.AddAsync(a));
        t.Inherits(Shared);
    });

    Table Own => new ListObjectObject(table).Own;

    int Count => Own.IsEmpty ? 0 : Own.DataRange.Rows;

    ListRowObject Row(int place) => new(table, new RangeObject(Own.Sheet, Own.DataRange with { Row = Own.DataRange.Row + place, LastRow = Own.DataRange.Row + place }));

    async ValueTask<VbaValue> AddAsync(VbaArguments a)
    {
        if (a.Has(0) && (a[0].ToInt32() < 1 || a[0].ToInt32() > Count + 1))
            throw ExcelErrors.OutOfRange();
        var row = Own.AddRow(a.Has(0) && a[0].ToInt32() <= Count ? a[0].ToInt32() - 1 : null);
        var made = Row(row - Own.DataRange.Row);
        await Excel.Placed(Own.Sheet, Own.Range with { Row = row, LastRow = row });
        return made;
    }

    public override VbaType Type => Described;

    public override object Identity => (table, "ListRows");

    public override VbaObject? Parent => new ListObjectObject(Own);
}

/// <summary>A row of a table's data, which follows its cells.</summary>
sealed class ListRowObject(Table table, RangeObject cells) : SheetPart(table.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ListRowObject>("ListRow", t =>
    {
        t.Get("Index As Long", o => o.Place + 1);
        t.Get("Range As Range", o => new RangeObject(o.Sheet, o.Own.DataRange with { Row = o.Own.DataRange.Row + o.Place, LastRow = o.Own.DataRange.Row + o.Place }));
        t.Get("InvalidData As Boolean", o => o.Place < 0 ? true : throw ExcelErrors.Failed());
        t.Hide("InvalidData");
        t.Method("Delete", async (o, _) =>
        {
            var (sheet, place) = (o.Sheet, o.Place);
            var row = o.Own.Range with { Row = o.Own.DataRange.Row + place, LastRow = o.Own.DataRange.Row + place };
            o.Own.DeleteRow(place);
            o.gone = true;
            await o.Excel.Altered(sheet, row);
        });
        t.Inherits(Shared);
    });

    bool gone;

    Table Own => new ListObjectObject(table).Own;

    /// <summary>The row's place among the data, from 0.</summary>
    /// <exception cref="VbaException">Error 424: the row was deleted.</exception>
    int Place => !gone && cells.Area.Row - Own.DataRange.Row is >= 0 and var place && place < Own.DataRange.Rows ? place : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override VbaObject? Parent => new ListObjectObject(Own);
}
