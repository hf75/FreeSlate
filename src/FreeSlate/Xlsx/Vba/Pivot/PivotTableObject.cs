using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A pivot table as macros see it: its fields, its settings, the cells it lies in and its commands.</summary>
sealed partial class PivotTableObject(PivotTable table) : PivotPart(table)
{
    public static readonly VbaType Described = VbaType.Of<PivotTableObject>("PivotTable", t =>
    {
        foreach (var name in new[] { "Name", "_Default", "Value" })
            t.Property(name + " As String", o => o.Table.Name, (o, v) => o.Rename(v.ToText()));
        t.Default("_Default");
        t.Hide("_Default");
        DescribeCells(t);
        DescribeFields(t);
        DescribeSettings(t);
        DescribeSource(t);
        DescribeCommands(t);
        DescribeOthers(t);
        // What only the cube of a server has, and the chart of a table that stands on no sheet, which Excel gives for none (measured).
        t.Fails("ChangeConnection, CreateCubeFile, AllocateChanges, CommitChanges, DiscardChanges, RefreshDataSourceValues, AllocationWeightExpression, PivotChart", () => ExcelErrors.Failed());
        t.Get("PivotRowAxis As PivotAxis", o => new PivotAxisObject(o.Table, true));
        t.Get("PivotColumnAxis As PivotAxis", o => new PivotAxisObject(o.Table, false));
        t.Method("PivotValueCell([rowline], [columnline]) As PivotValueCell", (o, a) => PivotValueCellObject.Of(o.Table, a));
        t.Get("PivotFormulas As PivotFormulas", o => new PivotFormulasObject(o.Table));
        // "Quick Explore": the item by another field; what is no hierarchy has no levels to go up and down (measured).
        t.Method("DrillTo(PivotItem As PivotItem, CubeField As CubeField, [PivotLine])", async (o, a) =>
        {
            var (item, field) = (a.Object<PivotItemObject>(0) ?? throw ExcelErrors.Invalid(), a.Object<CubeFieldObject>(1) ?? throw ExcelErrors.Invalid());
            o.Do("DrillTo", () => o.Table.DrillTo(item.Item, field.Entry.Unique));
            await o.UpdatedAsync();
            return default;
        });
        foreach (var signature in new[] { "DrillDown(PivotItem As PivotItem, [PivotLine])", "DrillUp(PivotItem As PivotItem, [PivotLine], [LevelUniqueName])" })
        {
            t.Method(signature, (o, a) => throw (a.Object<PivotItemObject>(0) is { } item && item.Item.Field.Meaning?.Entry.Hierarchy is { IsMade: true }
                ? ExcelErrors.NotDone("a hierarchy shown from one level to the next") : ExcelErrors.Failed()));
        }
        t.Get("CubeFields As CubeFields", o => o.Table.IsOnModel ? new CubeFieldsObject(o.Table) : throw ExcelErrors.CannotGet("CubeFields", "PivotTable"));
        t.Get("CalculatedMembers As CalculatedMembers", o => o.Table.IsOnModel ? new CalculatedMembersObject(o.Table) : throw ExcelErrors.CannotGet("CalculatedMembers", "PivotTable"));
        t.Method("ConvertToFormulas(ConvertFilters As Boolean)", (o, a) =>
        {
            if (!o.Table.IsOnModel)
                throw ExcelErrors.MethodFailed("ConvertToFormulas", "PivotTable");
            o.Do("ConvertToFormulas", () => o.Table.ConvertToFormulas(a[0].ToBoolean()));
        });
        t.Get("MDX As String", o => o.Table.IsOnModel && o.Table.Mdx is { } text ? text : throw ExcelErrors.CannotGet("MDX", "PivotTable"));
        // These raise 1004 where the source is no cube (measured); setting them to what they would be does nothing.
        t.Property("DisplayEmptyRow As Boolean", o => o.Table.IsOnModel ? o.Table.ShowEmptyRows : throw ExcelErrors.CannotGet("DisplayEmptyRow", "PivotTable"), (o, v) =>
        {
            if (o.Table.IsOnModel)
                o.Set("DisplayEmptyRow", () => o.Table.ShowEmptyRows = v.ToBoolean());
        });
        t.Property("DisplayEmptyColumn As Boolean", o => o.Table.IsOnModel ? o.Table.ShowEmptyColumns : throw ExcelErrors.CannotGet("DisplayEmptyColumn", "PivotTable"), (o, v) =>
        {
            if (o.Table.IsOnModel)
                o.Set("DisplayEmptyColumn", () => o.Table.ShowEmptyColumns = v.ToBoolean());
        });
        t.Property("ViewCalculatedMembers As Boolean", o => o.Table.IsOnModel ? true : throw ExcelErrors.CannotGet("ViewCalculatedMembers", "PivotTable"), (_, _) => { });
        t.Property("ChangeList As PivotTableChangeList", _ => throw ExcelErrors.CannotGet("ChangeList", "PivotTable"), (_, _) => { });
        t.Inherits(Shared);
    });

    /// <summary>What it has of slicers and charts.</summary>
    static partial void DescribeOthers(VbaTypeBuilder<PivotTableObject> t);

    public override VbaType Type => Described;

    public override object Identity => OriginTable;

    /// <summary>The sheet; the one behind a chart belongs to the workbook (measured).</summary>
    public override VbaObject? Parent => OriginTable.OnSheet ? Excel.ObjectOf(Sheet) : new WorkbookObject(Book);

    void Rename(string name) => Set("Name", () => Table.Name = name);

    // ---- The cells it lies in

    static void DescribeCells(VbaTypeBuilder<PivotTableObject> t)
    {
        t.Get("TableRange1 As Range", o => o.Cells(o.Table.Location));
        t.Get("TableRange2 As Range", o => o.Cells(o.Table.TableRange));
        t.Get("DataBodyRange As Range", o => o.Cells(o.Table.DataFields.Count > 0 ? o.Table.DataRange : o.Table.Location is { Rows: > 1 } empty ? empty with { Row = empty.Row + 1 } : throw ExcelErrors.CannotGet("DataBodyRange", "PivotTable")));
        t.Get("RowRange As Range", o => o.Cells(o.Table.RowRange, "RowRange"));
        t.Get("ColumnRange As Range", o => o.Cells(o.Table.ColumnRange, "ColumnRange"));
        t.Get("DataLabelRange As Range", o => o.Cells(o.Table.DataLabelRange, "DataLabelRange"));
        t.Get("PageRange As Range", o => o.Cells(o.Table.FilterRange, "PageRange"));
        t.Get("PageRangeCells As Range", o => o.Cells([.. o.Table.FilterCells], "PageRangeCells"));
        t.Property("Location As String", _ => throw ExcelErrors.NotDone("PivotTable.Location read, as in Excel,"), (o, v) => o.Move(v));
        t.Method("PivotSelect(Name As String, [Mode As XlPTSelectionMode = 0], [UseStandardName])", async (o, a) => await o.SelectAsync(a[0].ToText(), a.Whole(1, 0)));
        t.Method("_PivotSelect(Name As String, [Mode As XlPTSelectionMode = 0])", async (o, a) => await o.SelectAsync(a[0].ToText(), a.Whole(1, 0)));
        t.Property("PivotSelection As String", o => o.Selected("PivotSelection"), async (o, v) => await o.SelectAsync(v.ToText(), 0));
        t.Property("PivotSelectionStandard As String", o => o.Selected("PivotSelectionStandard"), async (o, v) => await o.SelectAsync(v.ToText(), 0));
        t.Property("SelectionMode As XlPTSelectionMode", o => o.Selected("SelectionMode").IsText ? 0 : 0, (o, _) => o.Selected("SelectionMode"));
        t.Hide("_PivotSelect");
        t.Method("GetPivotData([DataField], " + string.Join(", ", Enumerable.Range(1, 14).Select(i => $"[Field{i}], [Item{i}]")) + ") As Range", (o, a) => o.Find(a));
        t.Method("GetData(Name As String) As Double", (o, a) => o.Read(a[0].ToText()));
    }

    /// <summary>The part selected last; before that these members raise an error.</summary>
    VbaValue Selected(string property) => Excel.KeptOf(KeptBy).TryGetValue("PivotSelection", out var kept) ? kept : throw ExcelErrors.CannotGet(property, "PivotTable");

    RangeObject Cells(RangeRef? range, string property) => range is { } cells ? Cells(cells) : throw ExcelErrors.CannotGet(property, "PivotTable");

    /// <summary>Location = "Sheet2!R3C1": another place on the sheet; Excel moves a table to another sheet too, which the engine does not.</summary>
    void Move(VbaValue place)
    {
        var cells = PivotPlaces.Read(Excel, Sheet, place) ?? throw ExcelErrors.CannotSet("Location", "PivotTable");
        if (cells.Sheet != Sheet)
            throw ExcelErrors.NotDone("a pivot table moved to another sheet");
        Set("Location", () => Table.MoveTo(cells.Area.First.ToString()));
    }

    /// <summary>Selects a part of the table by its names, as the recorder writes it: "Region[East]", "'Sum of Sales'", "Column Grand Total".</summary>
    async ValueTask SelectAsync(string name, int mode)
    {
        if (Sheet != Excel.ActiveSheet)
            throw ExcelErrors.MethodFailed("PivotSelect", "PivotTable");
        // xlFirstRow is added to the others.
        var (cells, first) = (mode & 0xFF, (mode & 256) != 0);
        var kind = cells switch
        {
            1 => PivotAreaCells.Labels,
            2 => PivotAreaCells.Values,
            3 => PivotAreaCells.Corner,
            15 => PivotAreaCells.Button,
            4 => throw ExcelErrors.NotDone("the blank lines of a pivot table selected"),
            _ => PivotAreaCells.LabelsAndValues,
        };
        IReadOnlyList<RangeRef> ranges;
        try
        {
            ranges = Table.Ranges(Table.Area(name, kind, first));
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed("PivotSelect", "PivotTable");
        }
        if (ranges.Count == 0)
            throw ExcelErrors.MethodFailed("PivotSelect", "PivotTable");
        await Excel.SelectAsync(Sheet, ranges, ranges[0].First);
        Excel.KeptOf(KeptBy)["PivotSelection"] = name;
    }

    /// <summary>The cell with the value of a data field for some items; without arguments the grand total.</summary>
    VbaValue Find(VbaArguments a)
    {
        var table = Table;
        var data = table.DataFields.Count == 0 ? throw Missing() : 0;
        if (a.Has(0))
        {
            var name = a[0].ToText();
            data = -1;
            for (var i = 0; i < table.DataFields.Count && data < 0; i++)
            {
                if (string.Equals(table.DataFields[i].Caption, name, StringComparison.OrdinalIgnoreCase) || string.Equals(table.DataFields[i].SourceField.SourceName, name, StringComparison.OrdinalIgnoreCase))
                    data = i;
            }
        }
        if (data < 0)
            throw Missing();
        var wanted = new List<(int Field, int Item)>();
        for (var i = 1; i < 29 && a.Has(i); i += 2)
        {
            if (!a.Has(i + 1) || table.Field(a[i].ToText()) is not { } field)
                throw Missing();
            var item = a[i + 1];
            var found = field.Items.FirstOrDefault(own => Matches(own, item)) ?? throw Missing();
            wanted.Add((field.Index, found.Place));
        }
        // The filters above the table hold for all cells: an item they show is none that tells cells apart.
        wanted.RemoveAll(w => table.PageFields.Any(p => p.Index == w.Field));
        wanted.Sort();
        return new PivotReport(table).ValueOf(data, wanted) is { } cell ? Cells(new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column)) : throw Missing();

        static VbaException Missing() => ExcelErrors.CannotGet("GetPivotData", "PivotTable");
    }

    static bool Matches(PivotItem item, VbaValue wanted)
    {
        if (wanted.AsObject is { } holder)
            wanted = holder.GetDefault();
        return string.Equals(item.Name, wanted.ToText(), StringComparison.OrdinalIgnoreCase)
            || !wanted.IsText && item.Value.Kind is PivotValueKind.Number or PivotValueKind.Date && PivotItemObject.Of(item.Value) is var value && value.Kind != VbaKind.String && !wanted.IsText && value.ToDouble() == wanted.ToDouble();
    }

    /// <summary>GetData("'Sum of Sales' East"): a value by names in one text.</summary>
    VbaValue Read(string names)
    {
        try
        {
            // One value it must be: with several data fields one of them is named.
            if (Table.DataFields.Count > 1 && !Table.DataFields.Any(d => names.Contains(d.Caption, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("no data field is named");
            var ranges = Table.Ranges(Table.Area(names, PivotAreaCells.Values, false));
            if (ranges.Count > 0)
                return CellValues.Of(Sheet[ranges[^1].LastRow, ranges[^1].LastColumn]);
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
        }
        throw ExcelErrors.CannotGet("GetData", "PivotTable");
    }

    // ---- Its fields

    static void DescribeFields(VbaTypeBuilder<PivotTableObject> t)
    {
        t.Method("PivotFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.All, a, "PivotFields"));
        t.Get("RowFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Rows, a, "RowFields"));
        t.Get("ColumnFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Columns, a, "ColumnFields"));
        t.Get("PageFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Pages, a, "PageFields"));
        t.Get("DataFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Data, a, "DataFields"));
        t.Get("HiddenFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Hidden, a, "HiddenFields"));
        t.Get("VisibleFields([Index]) As Object", (o, a) => PivotFieldsObject.Of(o.Table, PivotFieldSet.Visible, a, "VisibleFields"));
        t.Get("DataPivotField As PivotField", o => new PivotFieldObject(o.Table.ValuesField));
        t.Method("CalculatedFields As CalculatedFields", (o, _) => new CalculatedFieldsObject(o.Table));
        t.Method("AddFields([RowFields], [ColumnFields], [PageFields], [AddToTable]) As Variant", async (o, a) => await o.AddFieldsAsync(a));
        t.Method("AddDataField(Field As Object, [Caption], [Function]) As PivotField", async (o, a) => await o.AddDataFieldAsync(a));
        t.Get("ActiveFilters As PivotFilters", o => new PivotFiltersObject(o.Table, null));
    }

    internal async ValueTask<VbaValue> AddFieldsAsync(VbaArguments a)
    {
        var (rows, columns, pages) = (PivotPlaces.Names(a[0]), PivotPlaces.Names(a[1]), PivotPlaces.Names(a[2]));
        // "Data" among the names is the field of the values, whose axis it says.
        PivotAxis? values = null;
        foreach (var (names, axis) in new[] { (rows, PivotAxis.Row), (columns, PivotAxis.Column) })
        {
            if (names?.RemoveAll(n => PivotFieldsObject.IsValues(Table, n) && Table.Field(n) == null) > 0)
                values = axis;
        }
        Do("AddFields", () =>
        {
            Table.PlaceFields(rows, columns, pages, a.Flag(3, false));
            if (values is { } on)
                Table.ValuesField.Orientation = on;
        });
        await UpdatedAsync();
        return true;
    }

    async ValueTask<VbaValue> AddDataFieldAsync(VbaArguments a)
    {
        var caption = a.Text(1);
        if (a[0].AsObject is CubeFieldObject cube)
        {
            PivotDataField? shown = null;
            Do("AddDataField", () => shown = Table.AddDataField(cube.Entry.Unique, null, string.IsNullOrEmpty(caption) ? null : caption));
            await UpdatedAsync();
            return new PivotFieldObject(shown!);
        }
        var field = a.Object<PivotFieldObject>(0) ?? throw ExcelErrors.Mismatch();
        PivotFunction? function = a.Has(2) ? PivotChoices.Functions.TryGet(a[2], out var wanted) ? wanted : throw ExcelErrors.MethodFailed("AddDataField", "PivotTable") : null;
        PivotDataField? made = null;
        Do("AddDataField", () =>
        {
            if (field.Source is not { } source || source.IsValues)
                throw new ArgumentException("no field of the source");
            // A field on an axis leaves it when it is summarized.
            if (field.Data == null && source.Orientation != PivotAxis.None)
                source.Orientation = PivotAxis.None;
            made = Table.AddDataField(source.SourceName, function, string.IsNullOrEmpty(caption) ? null : caption);
        });
        await UpdatedAsync();
        return new PivotFieldObject(made!);
    }

    // ---- Settings

    static void DescribeSettings(VbaTypeBuilder<PivotTableObject> t)
    {
        void Flag(string name, Func<PivotTable, bool> read, Action<PivotTable, bool> write) =>
            t.Property(name + " As Boolean", o => read(o.Table), (o, v) => o.Set(name, () => write(o.Table, v.ToBoolean())));
        void Text(string name, Func<PivotTable, string?> read, Action<PivotTable, string> write) =>
            t.Property(name + " As String", o => read(o.Table) ?? "", (o, v) => o.Set(name, () => write(o.Table, v.ToText())));
        // Of cubes: a macro of the recorder sets them for every table, to what they are without one.
        void Cube(string name, bool value) =>
            t.Property(name + " As Boolean", _ => value, (_, v) =>
            {
                if (v.ToBoolean() != value)
                    throw ExcelErrors.CannotSet(name, "PivotTable");
            });

        Flag("RowGrand", x => x.RowGrandTotals, (x, v) => x.RowGrandTotals = v);
        Flag("ColumnGrand", x => x.ColumnGrandTotals, (x, v) => x.ColumnGrandTotals = v);
        Flag("HasAutoFormat", x => x.AutoFit, (x, v) => x.AutoFit = v);
        Flag("PreserveFormatting", x => x.PreserveFormatting, (x, v) => x.PreserveFormatting = v);
        Flag("DisplayErrorString", x => x.ShowErrorCaption, (x, v) => x.ShowErrorCaption = v);
        Flag("DisplayNullString", x => x.ShowMissingCaption, (x, v) => x.ShowMissingCaption = v);
        Flag("EnableDrilldown", x => x.AllowDetails, (x, v) => x.AllowDetails = v);
        Flag("EnableFieldDialog", x => x.AllowFieldSettings, (x, v) => x.AllowFieldSettings = v);
        Flag("EnableFieldList", x => x.AllowFieldList, (x, v) => x.AllowFieldList = v);
        Flag("EnableWizard", x => x.AllowWizard, (x, v) => x.AllowWizard = v);
        Flag("EnableDataValueEditing", x => x.AllowValueEditing, (x, v) => x.AllowValueEditing = v);
        Flag("MergeLabels", x => x.MergeLabels, (x, v) => x.MergeLabels = v);
        Flag("PrintTitles", x => x.PrintTitles, (x, v) => x.PrintTitles = v);
        Flag("PrintDrillIndicators", x => x.PrintButtons, (x, v) => x.PrintButtons = v);
        Flag("RepeatItemsOnEachPrintedPage", x => x.RepeatItemsOnPrintedPages, (x, v) => x.RepeatItemsOnPrintedPages = v);
        Flag("InGridDropZones", x => x.ClassicLayout, (x, v) => x.ClassicLayout = v);
        Flag("DisplayFieldCaptions", x => x.ShowHeaders, (x, v) => x.ShowHeaders = v);
        Flag("ShowDrillIndicators", x => x.ShowButtons, (x, v) => x.ShowButtons = v);
        Flag("DisplayContextTooltips", x => x.ShowTooltips, (x, v) => x.ShowTooltips = v);
        Flag("AllowMultipleFilters", x => x.AllowMultipleFilters, (x, v) => x.AllowMultipleFilters = v);
        Flag("SortUsingCustomLists", x => x.SortUsingCustomLists, (x, v) => x.SortUsingCustomLists = v);
        Flag("FieldListSortAscending", x => x.SortFieldList, (x, v) => x.SortFieldList = v);
        Flag("ShowValuesRow", x => x.ShowValuesRow, (x, v) => x.ShowValuesRow = v);
        Flag("ManualUpdate", x => x.ManualUpdate, (x, v) => x.ManualUpdate = v);
        Flag("SaveData", x => x.Cache.SaveData, (x, v) => x.Cache.SaveData = v);
        Flag("ShowTableStyleRowHeaders", x => x.ShowRowHeaders, (x, v) => x.ShowRowHeaders = v);
        Flag("ShowTableStyleColumnHeaders", x => x.ShowColumnHeaders, (x, v) => x.ShowColumnHeaders = v);
        Flag("ShowTableStyleRowStripes", x => x.ShowRowStripes, (x, v) => x.ShowRowStripes = v);
        Flag("ShowTableStyleColumnStripes", x => x.ShowColumnStripes, (x, v) => x.ShowColumnStripes = v);
        Flag("ShowTableStyleLastColumn", x => x.ShowLastColumn, (x, v) => x.ShowLastColumn = v);
        Text("ErrorString", x => x.ErrorCaption, (x, v) => x.ErrorCaption = v);
        Text("NullString", x => x.MissingCaption, (x, v) => x.MissingCaption = v);
        Text("GrandTotalName", x => x.GrandTotalCaption ?? PivotWords.For(x.Workbook.Culture).GrandTotal, (x, v) => x.GrandTotalCaption = v);
        Text("CompactLayoutRowHeader", x => x.RowHeaderCaption ?? PivotWords.For(x.Workbook.Culture).RowLabels, (x, v) => x.RowHeaderCaption = v);
        Text("CompactLayoutColumnHeader", x => x.ColumnHeaderCaption ?? PivotWords.For(x.Workbook.Culture).ColumnLabels, (x, v) => x.ColumnHeaderCaption = v);
        Text("AlternativeText", x => x.AltText, (x, v) => x.AltText = v);
        Text("Summary", x => x.AltTextSummary, (x, v) => x.AltTextSummary = v);
        Text("Tag", x => x.Tag, (x, v) => x.Tag = v);
        Text("PageFieldStyle", x => x.FilterStyle, (x, v) => x.FilterStyle = v);
        Text("VacatedStyle", x => x.VacatedStyle, (x, v) => x.VacatedStyle = v);
        t.Property("CompactRowIndent As Long", o => o.Table.CompactRowIndent, (o, v) => o.Set("CompactRowIndent", () => o.Table.CompactRowIndent = v.ToInt32()));
        t.Property("PageFieldWrapCount As Long", o => o.Table.FiltersPerLine, (o, v) => o.Set("PageFieldWrapCount", () => o.Table.FiltersPerLine = v.ToInt32()));
        t.Property("PageFieldOrder As Long", o => o.Table.FiltersAcross ? 2 : 1, (o, v) => o.Set("PageFieldOrder", () => o.Table.FiltersAcross = v.ToInt32() switch { 1 => false, 2 => true, _ => throw new ArgumentException("an order of filters") }));
        // Without a style it is a text of one character, the null one (measured).
        t.Property("TableStyle2 As Variant", o => o.Table.StyleName is { } style ? new TableStyleObject(o.Book, style) : "\0", (o, v) => o.Set("TableStyle2", () => o.Table.StyleName = o.StyleOf(v)));
        // The older name tells nothing, whatever style there is (measured: vbaexcel3/27).
        t.Property("TableStyle As String", _ => "", (o, v) => o.Set("TableStyle", () => o.Table.StyleName = o.StyleOf(v)));
        t.Hide("TableStyle");
        Cube("TotalsAnnotation", false);
        Cube("DisplayMemberPropertyTooltips", true);
        Cube("CalculatedMembersInFilters", false);
        Cube("SubtotalHiddenPageItems", false);
        Cube("DisplayImmediateItems", true);
        Cube("ShowCellBackgroundFromOLAP", false);
        Cube("EnableWriteback", false);
        Cube("VisualTotals", true);
        Cube("VisualTotalsForSets", false);
        t.Kept("SmallGrid As Boolean", false);
        t.Kept("ShowPageMultipleItemLabel As Boolean", true);
        t.Kept("LayoutRowDefault As XlLayoutRowType", 0);
        t.Kept("AutoRefresh As Boolean", false);
        t.Kept("Allocation As XlAllocation", 1);
        t.Kept("AllocationValue As XlAllocationValue", 1);
        t.Kept("AllocationMethod As XlAllocationMethod", 1);
        t.Kept("InnerDetail As String", "");
        t.Get("Hidden As Boolean", o => !o.OriginTable.OnSheet);
        t.Get("Version As XlPivotTableVersionList", o => PivotChoices.Version(o.Table.Root, "createdVersion"));
    }

    /// <summary>The style a macro names; none by a name that no style has, which Excel takes without an error (measured: vbaexcel3/27).</summary>
    string? StyleOf(VbaValue value) => value.ToText() is { Length: > 0 } name && Book.Styles.TableStyle(name) != null ? name : null;

    // ---- Where it comes from

    static void DescribeSource(VbaTypeBuilder<PivotTableObject> t)
    {
        t.Method("PivotCache As PivotCache", (o, _) => new PivotCacheObject(o.Table.Cache));
        t.Property("CacheIndex As Long", o => PivotCacheObject.IndexOf(o.Table.Cache), (o, v) => o.Set("CacheIndex", () =>
        {
            var caches = o.Book.PivotCaches;
            o.Table.SetCache(v.ToInt32() is >= 1 and var at && at <= caches.Count ? caches[at - 1] : throw new ArgumentException("no such cache"));
        }));
        t.Property("SourceData As Variant", o => PivotPlaces.Told(o.Table.Cache, o.Book.Culture), (o, v) => o.TakeSource(v));
        t.Method("RefreshTable As Boolean", async (o, _) => await o.RefreshAsync());
        t.Method("Update", async (o, _) => await o.RefreshAsync());
        t.Get("RefreshDate As Date", o => o.Table.Cache.RefreshedDate is { } date ? VbaValue.Date(date) : throw ExcelErrors.CannotGet("RefreshDate", "PivotTable"));
        t.Get("RefreshName As String", o => o.Table.Cache.RefreshedBy ?? "");
        t.Method("ChangePivotCache(PivotCache)", async (o, a) => await o.ChangeCacheAsync(a[0]));
        t.Method("PivotTableWizard([SourceType], [SourceData], [TableDestination], [TableName], [RowGrand], [ColumnGrand], [SaveData], [HasAutoFormat], [AutoPage], [Reserved], [BackgroundQuery], [OptimizeCache], "
            + "[PageFieldOrder], [PageFieldWrapCount], [ReadData], [Connection])", async (o, a) => { await o.WizardAsync(a); return default; });
    }

    void TakeSource(VbaValue source) => Set("SourceData", () => Table.SetSource(PivotPlaces.Source(Excel, Book, source)));

    async ValueTask<VbaValue> RefreshAsync()
    {
        Excel.Settle(Book);
        var tables = Table.Cache.PivotTables;
        if (Table.Cache.Connection is { } through)
            await HostSource.RefreshAsync(Excel, Book, () => through.RefreshAsync());
        else
            Do("RefreshTable", Table.Refresh);
        foreach (var table in tables.Where(x => x.OnSheet))
            await new PivotTableObject(table).UpdatedAsync();
        return true;
    }

    async ValueTask ChangeCacheAsync(VbaValue cache)
    {
        if (cache.AsObject is not PivotCacheObject { } given)
        {
            TakeSource(cache);
            return;
        }
        Excel.Settle(Book);
        Do("ChangePivotCache", () =>
        {
            if (given.Pending is { } source)
                Table.SetSource(source.Name);
            else
                Table.SetCache(given.Cache);
        });
        if (given.Pending != null)
            given.Became(Table.Cache);
        await UpdatedAsync();
    }

    /// <summary>What the wizard changes of a table that is there: its source, its place, its name, some of its settings.</summary>
    internal async ValueTask WizardAsync(VbaArguments a)
    {
        if (a.Has(1))
        {
            Excel.Settle(Book);
            Do("PivotTableWizard", () => Table.SetSource(PivotPlaces.Source(Excel, Book, a[1])));
        }
        if (a.Has(2) && PivotPlaces.Read(Excel, Sheet, a[2]) is { } to && to.Sheet == Sheet && to.Area.First != Table.Location.First)
            Do("PivotTableWizard", () => Table.MoveTo(to.Area.First.ToString()));
        if (a.Has(3))
            Rename(a[3].ToText());
        if (a.Has(4))
            Set("RowGrand", () => Table.RowGrandTotals = a[4].ToBoolean());
        if (a.Has(5))
            Set("ColumnGrand", () => Table.ColumnGrandTotals = a[5].ToBoolean());
        if (a.Has(7))
            Set("HasAutoFormat", () => Table.AutoFit = a[7].ToBoolean());
        if (a.Has(12))
            Set("PageFieldOrder", () => Table.FiltersAcross = a[12].ToInt32() == 2);
        if (a.Has(13))
            Set("PageFieldWrapCount", () => Table.FiltersPerLine = a[13].ToInt32());
        await UpdatedAsync();
    }

    // ---- Commands

    static void DescribeCommands(VbaTypeBuilder<PivotTableObject> t)
    {
        t.Method("ClearTable", async (o, _) => { o.Do("ClearTable", o.Table.Clear); await o.UpdatedAsync(); return default; });
        t.Method("ClearAllFilters", async (o, _) => { o.Do("ClearAllFilters", o.Table.ClearFilters); await o.UpdatedAsync(); return default; });
        t.Method("RowAxisLayout(RowLayout As XlLayoutRowType)", (o, a) => o.Do("RowAxisLayout", () =>
        {
            var form = PivotChoices.Forms.TryGet(a[0], out var wanted) ? wanted : throw new ArgumentException("no such layout");
            o.Table.SetForm(form);
            // The outline and the compact form begin with the subtotals above the items, whatever was said before; the tabular one keeps what was said (measured).
            if (form != PivotForm.Tabular)
                o.Table.PlaceSubtotals(true);
        }));
        t.Method("SubtotalLocation(Location As XlSubtototalLocationType)", (o, a) => o.Do("SubtotalLocation", () => o.Table.PlaceSubtotals(a[0].ToInt32() switch { 1 => true, 2 => false, _ => throw new ArgumentException("a place") })));
        t.Method("RepeatAllLabels(Repeat As XlPivotFieldRepeatLabels)", (o, a) => o.Do("RepeatAllLabels", () => o.Table.RepeatLabels(a[0].ToInt32() switch { 1 => false, 2 => true, _ => throw new ArgumentException("a choice") })));
        t.Method("ShowPages([PageField]) As Variant", (o, a) =>
        {
            var field = a.Has(0) ? a[0].AsObject is PivotFieldObject { } given ? given.Source?.SourceName ?? "" : a[0].ToText() : o.Table.PageFields.FirstOrDefault()?.SourceName ?? "";
            o.Do("ShowPages", () => o.Table.ShowFilterPages(field));
            return true;
        });
        t.Method("ListFormulas", (o, _) => o.Do("ListFormulas", () => o.Table.ListFormulas()));
        t.Method("ApplyLayout", async o =>
        {
            o.Do("ApplyLayout", o.Table.UseDefaultLayout);
            await o.UpdatedAsync();
        });
        t.Refused("Format", "one of the old automatic formats");
    }
}
