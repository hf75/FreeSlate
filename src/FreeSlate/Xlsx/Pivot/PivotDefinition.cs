using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>Where a pivot field stands in its table.</summary>
public enum PivotAxis
{
    /// <summary>On no axis: the field is not shown (it may still be summarized as a data field).</summary>
    None,
    Row,
    Column,
    /// <summary>A filter above the table.</summary>
    Page,
}

/// <summary>How a data field summarizes its values, and how a field's subtotals do.</summary>
public enum PivotFunction
{
    Sum,
    Count,
    Average,
    Max,
    Min,
    Product,
    CountNumbers,
    StdDev,
    StdDevP,
    Var,
    VarP,

    /// <summary>How many different values there are: in tables on the data model alone.</summary>
    DistinctCount,
}

/// <summary>How a data field shows its values: as they are, or as a share of or a difference to others.</summary>
public enum PivotShowAs
{
    Normal,
    Difference,
    Percent,
    PercentDifference,
    RunningTotal,
    PercentOfRow,
    PercentOfColumn,
    PercentOfTotal,
    Index,
    PercentOfParentRow,
    PercentOfParentColumn,
    PercentOfParent,
    PercentOfRunningTotal,
    RankAscending,
    RankDescending,
}

/// <summary>An item of a pivot field as its table lists it.</summary>
sealed class ItemDefinition
{
    /// <summary>The item's place among the cache field's items (shared or group items); -1 for a subtotal or a blank item.</summary>
    public int Index = -1;

    /// <summary>The item's type: "data" for an item of the field, else the subtotal or blank it stands for.</summary>
    public string Type = "data";

    public bool Hidden;

    /// <summary>Whether the item's details are shown (false: collapsed).</summary>
    public bool ShowDetail = true;

    /// <summary>A member of a data model's hierarchy with others below it (c), which a button shows and hides, and one chosen by hand (s).</summary>
    public bool Children, Chosen;

    /// <summary>A caption in place of the item's value.</summary>
    public string? Caption;

    /// <summary>A calculated item.</summary>
    public bool Formula;

    /// <summary>An item no longer in the source (missing).</summary>
    public bool Missing;

    public XElement? Element;
}

/// <summary>A pivot field as its table has it.</summary>
sealed class FieldDefinition
{
    public int Index;
    public PivotAxis Axis;
    public bool DataField;
    public string? Caption;
    public bool Compact = true;
    public bool Outline = true;
    public bool SubtotalTop = true;
    public bool InsertBlankRow;
    public bool ShowAll = true;
    public bool DefaultSubtotal = true;
    public bool HideNewItems;
    public bool InsertPageBreak;
    public bool MultipleItemSelectionAllowed;
    public bool RepeatLabels;

    /// <summary>Whether the field has a button to filter it.</summary>
    public bool ShowDropDown = true;
    public int? NumberFormatId;

    /// <summary>The caption of the automatic subtotals in place of Excel's word (subtotalCaption); each "?" in it stands for the item.</summary>
    public string? SubtotalCaption;

    /// <summary>The subtotal functions shown beside the automatic one, in Excel's order.</summary>
    public List<PivotFunction> Subtotals = [];

    /// <summary>"manual", "ascending" or "descending".</summary>
    public string SortType = "manual";

    /// <summary>The data field the items are sorted by (autoSortScope); -1 for their values.</summary>
    public int SortByData = -1;

    /// <summary>The items of the line on the other axis whose values the items are sorted by, each with its field; none for the grand totals.</summary>
    public List<(int Field, int Item)> SortItems = [];

    public List<ItemDefinition> Items = [];

    public XElement? Element;

    /// <summary>Whether the field's subtotals are the automatic one only.</summary>
    public bool AutomaticOnly => DefaultSubtotal && Subtotals.Count == 0;

    /// <summary>Whether the field has just one subtotal, the automatic one or one of its own: there is room for it on its item's line (measured: p185).</summary>
    public bool SingleSubtotal => Subtotals.Count == 1 || AutomaticOnly;

    public bool HasSubtotals => DefaultSubtotal || Subtotals.Count > 0;

    /// <summary>Whether items are hidden, or on a data model members chosen or left out by hand.</summary>
    public bool IsPicked => Items.Exists(i => i.Type == "data" && (i.Hidden || i.Chosen)) || PivotMarkup.Flag(Element!, "dataSourceSort", false) && PivotMarkup.Flag(Element!, "includeNewItemsInFilter", false);
}

/// <summary>A data field: a field summarized in the table's body.</summary>
sealed class DataDefinition
{
    public string Name = "";
    public int Field;
    public PivotFunction Function;
    public PivotShowAs ShowAs;
    public int BaseField = -1;

    /// <summary>The base item by its place in the base field's items; Previous and Next as Excel writes them.</summary>
    public int BaseItem = PivotLayout.NoItem;

    public int? NumberFormatId;
    public XElement? Element;

    public const int PreviousItem = 1048828;
    public const int NextItem = 1048829;
}

/// <summary>A page field: a filter above the table.</summary>
sealed class PageDefinition
{
    public int Field;

    /// <summary>The item shown, by its place among the field's items; -1 for all.</summary>
    public int Item = -1;

    public string? Name;
    public string? Caption;

    /// <summary>Whether the filter shows one item: by its place, or as a member of a data model by its name.</summary>
    public bool ShowsOne => Item >= 0 || Name is { Length: > 0 } name && !name.EndsWith(".[All]", StringComparison.Ordinal);
}

/// <summary>What a pivot table's definition says, read once for laying the table out.</summary>
sealed class PivotDefinition
{
    public string Name = "";
    public RangeRef Location;

    /// <summary>Whether nothing but filters is left of the table, whose cells became formulas: it takes none below its filters.</summary>
    public bool FiltersAlone => FirstDataRow == 0 && Location.IsSingleCell && PageFields.Count > 0 && DataFields.Count + RowFields.Count + ColumnFields.Count == 0;
    public int FirstHeaderRow = 1;
    public int FirstDataRow = 1;
    public int FirstDataColumn = 1;
    public int RowPageCount;
    public int ColumnPageCount;

    public List<FieldDefinition> Fields = [];
    public List<int> RowFields = [];
    public List<int> ColumnFields = [];
    public List<PageDefinition> PageFields = [];
    public List<DataDefinition> DataFields = [];

    public bool DataOnRows;
    public int? DataPosition;
    public string DataCaption = "Values";
    public string? GrandTotalCaption;
    public string? ErrorCaption;
    public bool ShowError;
    public string? MissingCaption;
    public bool ShowMissing = true;
    public bool RowGrandTotals = true;
    public bool ColumnGrandTotals = true;
    public int Indent = 1;
    public bool Compact = true;
    public bool Outline;
    public bool CompactData = true;
    public bool OutlineData;
    public bool GridDropZones;
    public bool ShowMultipleLabel = true;
    public string? RowHeaderCaption;
    public string? ColumnHeaderCaption;
    public bool ShowHeaders = true;
    public bool MergeItem;
    public bool HideValuesRow;
    public bool ShowEmptyRow;
    public bool ShowEmptyColumn;
    public int PageWrap;
    public bool PageOverThenDown;

    /// <summary>The rows and columns of filters above the table: so many below each other as the table says, or beside each other, then the next column or row of them begins (measured: make p8, "filters …").</summary>
    public (int Rows, int Columns) FilterRoom
    {
        get
        {
            var (count, line) = (PageFields.Count, FilterLine);
            var lines = (count + line - 1) / line;
            return PageOverThenDown ? (lines, Math.Min(count, line)) : (Math.Min(count, line), lines);
        }
    }

    /// <summary>Where a filter stands among those above the table: rows down, columns of filters across.</summary>
    public (int Down, int Across) FilterPlace(int index) => PageOverThenDown ? (index / FilterLine, index % FilterLine) : (index % FilterLine, index / FilterLine);

    int FilterLine => PageWrap > 0 ? PageWrap : Math.Max(1, PageFields.Count);

    /// <summary>Whether the headers are printed on each page as titles, and whether the outer labels are repeated on each.</summary>
    public bool FieldPrintTitles;
    public bool ItemPrintTitles;
    public bool ShowItems = true;

    /// <summary>Whether items have buttons that open and close what lies inside them, and whether these are printed.</summary>
    public bool ShowDrill = true;
    public bool PrintDrill;

    /// <summary>Whether the formats of the table's parts are kept when the table is laid out anew.</summary>
    public bool PreserveFormatting = true;

    /// <summary>The filters of labels, dates and values, in their order.</summary>
    public List<FilterDefinition> Filters = [];

    /// <summary>The fields a filter of their labels or values filters.</summary>
    public HashSet<int> FilteredFields = [];

    /// <summary>The table shows no field.</summary>
    public bool IsEmpty => RowFields.Count + ColumnFields.Count + PageFields.Count + DataFields.Count == 0;

    internal static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    public static PivotDefinition Read(XElement root)
    {
        var main = root.Name.Namespace;
        var definition = new PivotDefinition
        {
            Name = PivotMarkup.Decode((string?)root.Attribute("name")) ?? "",
            DataOnRows = PivotMarkup.Flag(root, "dataOnRows", false),
            DataPosition = PivotMarkup.Int(root, "dataPosition"),
            DataCaption = PivotMarkup.Decode((string?)root.Attribute("dataCaption")) ?? "Values",
            GrandTotalCaption = PivotMarkup.Decode((string?)root.Attribute("grandTotalCaption")),
            ErrorCaption = PivotMarkup.Decode((string?)root.Attribute("errorCaption")),
            ShowError = PivotMarkup.Flag(root, "showError", false),
            MissingCaption = PivotMarkup.Decode((string?)root.Attribute("missingCaption")),
            ShowMissing = PivotMarkup.Flag(root, "showMissing", true),
            RowGrandTotals = PivotMarkup.Flag(root, "rowGrandTotals", true),
            ColumnGrandTotals = PivotMarkup.Flag(root, "colGrandTotals", true),
            Indent = PivotMarkup.Int(root, "indent") ?? 1,
            Compact = PivotMarkup.Flag(root, "compact", true),
            Outline = PivotMarkup.Flag(root, "outline", false),
            CompactData = PivotMarkup.Flag(root, "compactData", true),
            OutlineData = PivotMarkup.Flag(root, "outlineData", false),
            GridDropZones = PivotMarkup.Flag(root, "gridDropZones", false),
            ShowMultipleLabel = PivotMarkup.Flag(root, "showMultipleLabel", true),
            RowHeaderCaption = PivotMarkup.Decode((string?)root.Attribute("rowHeaderCaption")),
            ColumnHeaderCaption = PivotMarkup.Decode((string?)root.Attribute("colHeaderCaption")),
            ShowHeaders = PivotMarkup.Flag(root, "showHeaders", true),
            MergeItem = PivotMarkup.Flag(root, "mergeItem", false),
            ShowEmptyRow = PivotMarkup.Flag(root, "showEmptyRow", false),
            ShowEmptyColumn = PivotMarkup.Flag(root, "showEmptyCol", false),
            PageWrap = PivotMarkup.Int(root, "pageWrap") ?? 0,
            PageOverThenDown = PivotMarkup.Flag(root, "pageOverThenDown", false),
            FieldPrintTitles = PivotMarkup.Flag(root, "fieldPrintTitles", false),
            ItemPrintTitles = PivotMarkup.Flag(root, "itemPrintTitles", false),
            ShowItems = PivotMarkup.Flag(root, "showItems", true),
            ShowDrill = PivotMarkup.Flag(root, "showDrill", true),
            PrintDrill = PivotMarkup.Flag(root, "printDrill", false),
            PreserveFormatting = PivotMarkup.Flag(root, "preserveFormatting", true),
        };
        if (root.Element(main + "location") is { } location)
        {
            if ((string?)location.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range))
                definition.Location = range;
            definition.FirstHeaderRow = PivotMarkup.Int(location, "firstHeaderRow") ?? 1;
            definition.FirstDataRow = PivotMarkup.Int(location, "firstDataRow") ?? 1;
            definition.FirstDataColumn = PivotMarkup.Int(location, "firstDataCol") ?? 1;
            definition.RowPageCount = PivotMarkup.Int(location, "rowPageCount") ?? 0;
            definition.ColumnPageCount = PivotMarkup.Int(location, "colPageCount") ?? 0;
        }
        foreach (var ext in root.Element(main + "extLst")?.Elements() ?? [])
        {
            if (ext.Element(X14 + "pivotTableDefinition") is { } x14)
                // Excel reads this only in tables an Excel that knew of it has laid out last (measured with 170 tables).
                definition.HideValuesRow = PivotMarkup.Flag(x14, "hideValuesRow", false) && PivotMarkup.Int(root, "updatedVersion") >= 4;
        }
        var index = 0;
        foreach (var element in root.Element(main + "pivotFields")?.Elements(main + "pivotField") ?? [])
            definition.Fields.Add(ReadField(element, index++));
        for (var f = 0; f < definition.Fields.Count; f++)
        {
            // A member with others below it shows them where it was opened (d), or where all of its level are, as the field of the next level says.
            var all = f + 1 < definition.Fields.Count && PivotMarkup.Flag(definition.Fields[f + 1].Element!, "allDrilled", false);
            foreach (var item in definition.Fields[f].Items)
                item.ShowDetail &= !item.Children || all || PivotMarkup.Flag(item.Element!, "d", false);
        }
        foreach (var field in root.Element(main + "rowFields")?.Elements(main + "field") ?? [])
            definition.RowFields.Add(PivotMarkup.Int(field, "x") ?? 0);
        foreach (var field in root.Element(main + "colFields")?.Elements(main + "field") ?? [])
            definition.ColumnFields.Add(PivotMarkup.Int(field, "x") ?? 0);
        foreach (var page in root.Element(main + "pageFields")?.Elements(main + "pageField") ?? [])
        {
            definition.PageFields.Add(new PageDefinition
            {
                Field = PivotMarkup.Int(page, "fld") ?? 0,
                Item = PivotMarkup.Int(page, "item") ?? -1,
                Name = PivotMarkup.Decode((string?)page.Attribute("name")),
                Caption = PivotMarkup.Decode((string?)page.Attribute("cap")),
            });
        }
        foreach (var filter in root.Element(main + "filters")?.Elements(main + "filter") ?? [])
        {
            definition.Filters.Add(FilterDefinition.Read(filter));
            definition.FilteredFields.Add(definition.Filters[^1].Field);
        }
        foreach (var data in root.Element(main + "dataFields")?.Elements(main + "dataField") ?? [])
            definition.DataFields.Add(ReadData(data));
        return definition;
    }

    static FieldDefinition ReadField(XElement element, int index)
    {
        var main = element.Name.Namespace;
        var field = new FieldDefinition
        {
            Index = index,
            Element = element,
            Axis = (string?)element.Attribute("axis") switch
            {
                "axisRow" => PivotAxis.Row,
                "axisCol" => PivotAxis.Column,
                "axisPage" => PivotAxis.Page,
                _ => PivotAxis.None,
            },
            DataField = PivotMarkup.Flag(element, "dataField", false),
            Caption = PivotMarkup.Decode((string?)element.Attribute("name")),
            Compact = PivotMarkup.Flag(element, "compact", true),
            Outline = PivotMarkup.Flag(element, "outline", true),
            SubtotalTop = PivotMarkup.Flag(element, "subtotalTop", true),
            InsertBlankRow = PivotMarkup.Flag(element, "insertBlankRow", false),
            ShowAll = PivotMarkup.Flag(element, "showAll", true),
            DefaultSubtotal = PivotMarkup.Flag(element, "defaultSubtotal", true),
            HideNewItems = PivotMarkup.Flag(element, "hideNewItems", false),
            InsertPageBreak = PivotMarkup.Flag(element, "insertPageBreak", false),
            MultipleItemSelectionAllowed = PivotMarkup.Flag(element, "multipleItemSelectionAllowed", false),
            ShowDropDown = PivotMarkup.Flag(element, "showDropDowns", true),
            NumberFormatId = PivotMarkup.Int(element, "numFmtId"),
            SortType = (string?)element.Attribute("sortType") ?? "manual",
            SubtotalCaption = PivotMarkup.Decode((string?)element.Attribute("subtotalCaption")),
        };
        field.Subtotals = SubtotalsOf(element);
        foreach (var ext in element.Element(main + "extLst")?.Elements() ?? [])
        {
            if (ext.Element(X14 + "pivotField") is { } x14)
                field.RepeatLabels = PivotMarkup.Flag(x14, "fillDownLabels", false);
        }
        if (element.Element(main + "autoSortScope") is { } scope)
        {
            // The scope names the data field by its place among the values field's items: <reference field="4294967294"><x v="0"/></reference>.
            foreach (var reference in scope.Descendants(main + "reference"))
            {
                if ((string?)reference.Attribute("field") is "4294967294" or "-2" && reference.Element(main + "x") is { } x)
                    field.SortByData = PivotMarkup.Int(x, "v") ?? 0;
                else if (PivotMarkup.Int(reference, "field") is >= 0 and var other && reference.Element(main + "x") is { } one)
                    field.SortItems.Add((other, PivotMarkup.Int(one, "v") ?? 0));
            }
        }
        foreach (var item in element.Element(main + "items")?.Elements(main + "item") ?? [])
        {
            field.Items.Add(new ItemDefinition
            {
                Element = item,
                Index = PivotMarkup.Int(item, "x") ?? -1,
                Type = (string?)item.Attribute("t") ?? "data",
                Hidden = PivotMarkup.Flag(item, "h", false),
                ShowDetail = PivotMarkup.Flag(item, "sd", true) && PivotMarkup.Flag(item, "e", true),
                Children = PivotMarkup.Flag(item, "c", false),
                Chosen = PivotMarkup.Flag(item, "s", false),
                Caption = PivotMarkup.Decode((string?)item.Attribute("n")),
                Formula = PivotMarkup.Flag(item, "f", false),
                Missing = PivotMarkup.Flag(item, "m", false),
            });
        }
        return field;
    }

    /// <summary>The attributes of a field for the subtotals of a function, in the order Excel shows them.</summary>
    public static readonly (string Attribute, PivotFunction Function)[] SubtotalAttributes =
    [
        ("sumSubtotal", PivotFunction.Sum), ("countASubtotal", PivotFunction.Count), ("avgSubtotal", PivotFunction.Average),
        ("maxSubtotal", PivotFunction.Max), ("minSubtotal", PivotFunction.Min), ("productSubtotal", PivotFunction.Product),
        ("countSubtotal", PivotFunction.CountNumbers), ("stdDevSubtotal", PivotFunction.StdDev), ("stdDevPSubtotal", PivotFunction.StdDevP),
        ("varSubtotal", PivotFunction.Var), ("varPSubtotal", PivotFunction.VarP),
    ];

    /// <summary>The functions a field shows subtotals of, beside the automatic one.</summary>
    public static List<PivotFunction> SubtotalsOf(XElement field) =>
        [.. SubtotalAttributes.Where(s => PivotMarkup.Flag(field, s.Attribute, false)).Select(s => s.Function)];

    static DataDefinition ReadData(XElement element)
    {
        var main = element.Name.Namespace;
        var data = new DataDefinition
        {
            Element = element,
            Name = PivotMarkup.Decode((string?)element.Attribute("name")) ?? "",
            Field = PivotMarkup.Int(element, "fld") ?? 0,
            Function = FunctionOf((string?)element.Attribute("subtotal")),
            ShowAs = (string?)element.Attribute("showDataAs") switch
            {
                "difference" => PivotShowAs.Difference,
                "percent" => PivotShowAs.Percent,
                "percentDiff" => PivotShowAs.PercentDifference,
                "runTotal" => PivotShowAs.RunningTotal,
                "percentOfRow" => PivotShowAs.PercentOfRow,
                "percentOfCol" => PivotShowAs.PercentOfColumn,
                "percentOfTotal" => PivotShowAs.PercentOfTotal,
                "index" => PivotShowAs.Index,
                _ => PivotShowAs.Normal,
            },
            BaseField = PivotMarkup.Int(element, "baseField") ?? -1,
            BaseItem = (int)(PivotMarkup.UInt(element, "baseItem") ?? PivotLayout.NoItem),
            NumberFormatId = PivotMarkup.Int(element, "numFmtId"),
        };
        foreach (var ext in element.Element(main + "extLst")?.Elements() ?? [])
        {
            if (ext.Element(X14 + "dataField") is { } x14 && (string?)x14.Attribute("pivotShowAs") is { } showAs)
            {
                data.ShowAs = showAs switch
                {
                    "percentOfParent" => PivotShowAs.PercentOfParent,
                    "percentOfParentRow" => PivotShowAs.PercentOfParentRow,
                    "percentOfParentCol" => PivotShowAs.PercentOfParentColumn,
                    "percentOfRunningTotal" => PivotShowAs.PercentOfRunningTotal,
                    "rankAscending" => PivotShowAs.RankAscending,
                    "rankDescending" => PivotShowAs.RankDescending,
                    _ => data.ShowAs,
                };
            }
        }
        return data;
    }

    public static PivotFunction FunctionOf(string? name) => name switch
    {
        "count" => PivotFunction.Count,
        "average" => PivotFunction.Average,
        "max" => PivotFunction.Max,
        "min" => PivotFunction.Min,
        "product" => PivotFunction.Product,
        "countNums" => PivotFunction.CountNumbers,
        "stdDev" => PivotFunction.StdDev,
        "stdDevp" => PivotFunction.StdDevP,
        "var" => PivotFunction.Var,
        "varp" => PivotFunction.VarP,
        _ => PivotFunction.Sum,
    };

    public static string FunctionName(PivotFunction function) => function switch
    {
        PivotFunction.Count => "count",
        PivotFunction.Average => "average",
        PivotFunction.Max => "max",
        PivotFunction.Min => "min",
        PivotFunction.Product => "product",
        PivotFunction.CountNumbers => "countNums",
        PivotFunction.StdDev => "stdDev",
        PivotFunction.StdDevP => "stdDevp",
        PivotFunction.Var => "var",
        PivotFunction.VarP => "varp",
        _ => "sum",
    };

    /// <summary>The type of an item standing for a field's subtotal of a function (item t).</summary>
    public static string SubtotalType(PivotFunction function) => function switch
    {
        PivotFunction.Sum => "sum",
        PivotFunction.Count => "countA",
        PivotFunction.Average => "avg",
        PivotFunction.Max => "max",
        PivotFunction.Min => "min",
        PivotFunction.Product => "product",
        PivotFunction.CountNumbers => "count",
        PivotFunction.StdDev => "stdDev",
        PivotFunction.StdDevP => "stdDevP",
        PivotFunction.Var => "var",
        _ => "varP",
    };

    /// <summary>The function of a subtotal of its own by the type items and lines give it; null for no such type.</summary>
    public static PivotFunction? SubtotalFunction(string type)
    {
        for (var function = PivotFunction.Sum; function <= PivotFunction.VarP; function++)
        {
            if (SubtotalType(function) == type)
                return function;
        }
        return null;
    }

    /// <summary>The axis fields of an axis: the values field (-2) in its place where the data fields are on it.</summary>
    public List<int> Axis(PivotAxis axis) => axis == PivotAxis.Row ? RowFields : ColumnFields;
}
