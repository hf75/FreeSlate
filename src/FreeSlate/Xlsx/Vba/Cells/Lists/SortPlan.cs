using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A key of a Sort object, as a macro gave it or a file keeps it.</summary>
sealed class SortKey(RangeObject cells)
{
    /// <summary>The cells given for it: what counts is their column, or their row where columns are sorted.</summary>
    public RangeObject Cells { get; set; } = cells;

    public SortOn On { get; set; }

    public bool Descending { get; set; }

    public bool TextAsNumbers { get; set; }

    /// <summary>An order of its own: words with commas between them, or the number of one of the application's lists; Empty for none.</summary>
    public VbaValue Order { get; set; }

    /// <summary>The color it looks for, as the fill or the font of a cell.</summary>
    public FormatChange Look { get; set; } = new();

    /// <summary>The icon it looks for: a set's name in files and the icon's number in it, from 1.</summary>
    public (string Set, int Number)? Icon { get; set; }

    /// <summary>The field of rich values it sorts by.</summary>
    public VbaValue SubField { get; set; }
}

/// <summary>
/// What a Sort object sorts and how. Excel has one for each sheet, each filter and each table, which stays the same whenever a macro asks for it. It follows what
/// the file keeps: a sort another program part did, or took back, is what the object tells next.
/// </summary>
abstract class SortPlan(ExcelApplication excel)
{
    readonly List<SortKey> keys = [];
    int method = 1;
    int orientation = 1;
    bool matchCase;
    RangeObject? range;

    /// <summary>What the file kept of the sort when it was last looked at, without its places, and those places.</summary>
    string known = "";
    List<RangeObject> places = [];

    protected ExcelApplication Excel => excel;

    /// <summary>The sheet sorted.</summary>
    public abstract Worksheet Sheet { get; }

    /// <summary>The object whose Sort it is.</summary>
    public abstract VbaObject? Parent { get; }

    /// <summary>What the file keeps of the last sort; null where there was none.</summary>
    protected abstract XElement? State { get; }

    /// <summary>Whether it is a macro's to say what is sorted: of a filter and of a table that is known.</summary>
    public abstract bool IsFree { get; }

    public List<SortKey> Keys
    {
        get
        {
            Follow();
            return keys;
        }
    }

    /// <summary>The cells sorted; null where nobody said.</summary>
    public virtual RangeObject? Range
    {
        get
        {
            Follow();
            return range;
        }
        set
        {
            Follow();
            range = value;
        }
    }

    /// <summary>XlYesNoGuess: whether the first row holds headers.</summary>
    public int Header { get; set; }

    public bool MatchCase
    {
        get
        {
            Follow();
            return matchCase;
        }
        set
        {
            Follow();
            matchCase = value;
        }
    }

    /// <summary>XlSortOrientation: 1 where rows change places, 2 where columns do.</summary>
    public int Orientation
    {
        get
        {
            Follow();
            return orientation;
        }
        set
        {
            Follow();
            orientation = value;
        }
    }

    /// <summary>XlSortMethod, which counts for Chinese alone: by sounds or by strokes.</summary>
    public int Method
    {
        get => method;
        set => method = value;
    }

    /// <summary>What Range.Sort was told last on the sheet: what a call leaves out is as it was then, whatever became of the keys (measured).</summary>
    public SortHabits Habits { get; set; } = new();

    /// <summary>Takes all keys away, and with them the range (measured).</summary>
    public void Clear()
    {
        Follow();
        keys.Clear();
        range = null;
        (matchCase, orientation, method) = (false, 1, 1);
    }

    /// <summary>Sorts. Without a key or a range, or with a key that lies elsewhere, nothing happens (measured).</summary>
    /// <returns>Whether anything was sorted.</returns>
    /// <exception cref="VbaException">Error 1004: a key has several columns, or Excel refuses to sort the cells.</exception>
    public bool Apply()
    {
        if (Range is not { } cells || Keys.Count == 0)
            return false;
        var rows = orientation != 2;
        var area = cells.Area;
        var fields = new List<SortField>();
        foreach (var key in keys)
        {
            var place = key.Cells.Area;
            if ((rows ? place.Columns : place.Rows) > 1 || cells.Sheet != Sheet)
                throw ExcelErrors.MethodFailed("Apply", "Sort");
            var index = rows ? place.Column : place.Row;
            if (key.Cells.Sheet != Sheet || (rows ? index < area.Column || index > area.LastColumn : index < area.Row || index > area.LastRow))
                return false;
            fields.Add(Field(key, index));
        }
        excel.Settle(Sheet.Workbook);
        Sort(area, fields);
        Learn();
        return true;
    }

    /// <summary>Sorts by keys that are right.</summary>
    protected abstract void Sort(RangeRef area, IReadOnlyList<SortField> fields);

    /// <summary>Remembers a sort done otherwise: that of Range.Sort.</summary>
    public void Set(RangeObject sorted, IEnumerable<SortKey> by, bool matchCase, int orientation)
    {
        keys.Clear();
        keys.AddRange(by);
        (range, this.matchCase, this.orientation) = (sorted, matchCase, orientation);
        Learn();
    }

    /// <summary>A key as the engine has it.</summary>
    public SortField Field(SortKey key, int index)
    {
        var styles = Sheet.Workbook.Styles;
        var color = key.On == SortOn.FontColor ? key.Look.FontColor : key.Look.Fill is { Pattern: not FillPattern.None } fill ? fill.Foreground ?? fill.Background : null;
        return new SortField(index, key.Descending)
        {
            On = key.On, TextAsNumbers = key.TextAsNumbers, CustomOrder = key.On == SortOn.Values ? Words(Sheet.Workbook, key.Order) : null,
            Color = key.On is SortOn.CellColor or SortOn.FontColor && color is { Kind: not ColorKind.Automatic } given ? styles.Resolve(given) : null,
            IconSet = key.On == SortOn.Icon ? key.Icon?.Set : null, Icon = key.On == SortOn.Icon ? key.Icon?.Number ?? 0 : 0, Cells = key.Cells.Area,
            Field = key.On == SortOn.Values && key.SubField.IsText && key.SubField.ToText() is { Length: > 0 } part ? part : null,
        };
    }

    /// <summary>The words of an order a macro gives: a text of them, or the number of a list; null for the order of values.</summary>
    static IReadOnlyList<string>? Words(Workbook book, VbaValue order) => order.IsText
        ? order.ToText().Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries) is { Length: > 0 } words ? words : null
        : order.IsNumber ? List(book, order.ToInt32()) : null;

    /// <summary>One of the lists the application knows, by its number from 1; null where there is none.</summary>
    public static IReadOnlyList<string>? List(Workbook book, int number) => number < 1 ? null : CustomLists.Of(book).ElementAtOrDefault(number - 1);

    /// <summary>Takes over what the file keeps where it is no longer what it was: another part of the program sorted, or took a sort back. Cells that moved only are the same still.</summary>
    void Follow()
    {
        var state = State;
        var (bare, cells) = Parts(state);
        if (bare == known && cells.Count == places.Count && cells.Zip(places).All(p => p.Second.Exists && p.First == p.Second.Area))
            return;
        keys.Clear();
        (range, matchCase, orientation) = (null, false, 1);
        if (KeptSort.Read(Sheet.Workbook, state) is { } kept)
        {
            (range, matchCase, orientation) = (new RangeObject(Sheet, kept.Range), kept.MatchCase, kept.Columns ? 2 : 1);
            foreach (var (place, field) in kept.Keys)
            {
                keys.Add(new SortKey(new RangeObject(Sheet, place))
                {
                    On = field.On, Descending = field.Descending, TextAsNumbers = field.TextAsNumbers, Order = field.CustomOrder is { } words ? string.Join(",", words) : default,
                    Look = field.Color is not { } rgb ? new() : field.On == SortOn.FontColor ? new() { FontColor = StyleColor.FromRgb(rgb) } : new() { Fill = CellFill.Solid(StyleColor.FromRgb(rgb)) },
                    Icon = field.IconSet is { } set ? (set, field.Icon) : null, SubField = field.Field is { } part ? part : default(VbaValue),
                });
            }
        }
        Learn();
    }

    /// <summary>What the file keeps now is what the object tells.</summary>
    protected void Learn()
    {
        var (bare, cells) = Parts(State);
        known = bare;
        places = [.. cells.Select(c => new RangeObject(Sheet, c))];
    }

    /// <summary>What a file keeps of a sort, apart from its places, and these.</summary>
    static (string Bare, List<RangeRef> Cells) Parts(XElement? state)
    {
        if (state == null)
            return ("", []);
        var bare = new XElement(state);
        var cells = new List<RangeRef>();
        foreach (var element in bare.DescendantsAndSelf())
        {
            if (element.Attribute("ref") is not { } place)
                continue;
            if (RangeRef.TryParse(place.Value, out var range))
                cells.Add(range);
            place.Remove();
        }
        return (bare.ToString(SaveOptions.DisableFormatting), cells);
    }
}

/// <summary>What Range.Sort was told last on a sheet: the order of each key, which list orders them, case and direction. Whether there are headers is not among it: they have to be named each time.</summary>
sealed record SortHabits
{
    public int Order1 { get; init; } = 1;
    public int Order2 { get; init; } = 1;
    public int Order3 { get; init; } = 1;
    public int List { get; init; } = 1;
    public bool MatchCase { get; init; }
    public int Orientation { get; init; } = 1;
}

/// <summary>The sort of a sheet's cells (Worksheet.Sort).</summary>
sealed class SheetSort(ExcelApplication excel, Worksheet sheet) : SortPlan(excel)
{
    public override Worksheet Sheet => sheet;

    public override VbaObject? Parent => Excel.ObjectOf(sheet);

    public override bool IsFree => true;

    protected override XElement? State => sheet.Sections.Find(s => s.Name == "sortState")?.Markup is { } markup ? Editing.SheetMarkup.Parse(markup) : null;

    // Where nobody says whether there are headers there are none (measured).
    protected override void Sort(RangeRef area, IReadOnlyList<SortField> fields) =>
        sheet.Sort(area, fields, Header == 1 ? SortHeader.Yes : SortHeader.No, MatchCase, Orientation == 2 ? SortOrientation.Columns : SortOrientation.Rows);
}

/// <summary>The sort of a sheet's filter (AutoFilter.Sort).</summary>
sealed class FilterSort : SortPlan
{
    readonly Worksheet sheet;

    public FilterSort(ExcelApplication excel, Worksheet sheet) : base(excel) => (this.sheet, Header) = (sheet, 1);

    public override Worksheet Sheet => sheet;

    public override VbaObject? Parent => new AutoFilterObject(sheet, null);

    public override bool IsFree => false;

    public override RangeObject? Range => sheet.AutoFilterRange is { } area ? new RangeObject(sheet, area) : null;

    protected override XElement? State => Filtering.Markup(sheet)?.Elements().FirstOrDefault(e => e.Name.LocalName == "sortState");

    protected override void Sort(RangeRef area, IReadOnlyList<SortField> fields) => sheet.SortFilter(fields, MatchCase);
}

/// <summary>The sort of a table (ListObject.Sort, and that of its filter).</summary>
sealed class TableSort : SortPlan
{
    readonly Table table;

    public TableSort(ExcelApplication excel, Table table) : base(excel) => (this.table, Header) = (table, 1);

    public override Worksheet Sheet => table.Sheet;

    public override VbaObject? Parent => new ListObjectObject(table);

    public override bool IsFree => false;

    /// <summary>The table without its totals.</summary>
    public override RangeObject? Range => new(table.Sheet, table.Range with { LastRow = table.Range.LastRow - table.TotalsRows });

    protected override XElement? State => KeptSort.Markup(table);

    protected override void Sort(RangeRef area, IReadOnlyList<SortField> fields) => table.Sort(fields, MatchCase);
}
