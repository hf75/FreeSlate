using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// How a pivot table lies in its sheet: what each of its rows and columns of data shows, as the definition lists it
/// (rowItems, colItems), and the columns the labels of its row fields stand in.
/// </summary>
sealed class PivotFrame
{
    public enum Kind : byte { Data, Subtotal, Blank, Grand }

    /// <summary>
    /// A row or column of data: what it shows, and the levels of the first and the last field it shows an item of, -1 for
    /// none; the items by their places among their fields' ones.
    /// </summary>
    public readonly record struct Line(Kind Kind, int First, int Level, int[] Items)
    {
        /// <summary>The data field the line shows, where the data fields stand on its axis.</summary>
        public int Data { get; init; }

        /// <summary>The function of a subtotal of its own; null for the automatic one and for other lines.</summary>
        public PivotFunction? Function { get; init; }

        /// <summary>Whether an item of a level begins with the line, or its subtotal is.</summary>
        public bool Begins(int level) => (Kind == Kind.Data ? First : Level) <= level;

        /// <summary>The item of a level the line begins with, by its place among the field's; -1 for none.</summary>
        public int Item(int level) => Kind == Kind.Data && level >= First && level <= Level ? Items[level - First] : -1;
    }

    public PivotDefinition Definition { get; }

    /// <summary>The table without its filters, and its cells below the headers and right of the labels.</summary>
    public RangeRef Body { get; }
    public RangeRef Data { get; }

    public Line[] Rows { get; }
    public Line[] Columns { get; }

    /// <summary>For each row field the column of the table its labels stand in, and whether its items have lines of their own above those inside them.</summary>
    public int[] Places { get; }
    public bool[] Outlined { get; }

    /// <summary>The first field whose labels stand in the same column as a field's.</summary>
    public int[] Leaders { get; }

    public PivotFrame(PivotTable table)
    {
        Definition = table.Definition;
        Body = Definition.Location;
        Data = Body with { Row = Body.Row + Definition.FirstDataRow, Column = Body.Column + Definition.FirstDataColumn };
        Rows = Read(table, "rowItems");
        Columns = Read(table, "colItems");
        var fields = Definition.RowFields;
        (Places, Outlined, Leaders) = (new int[fields.Count], new bool[fields.Count], new int[fields.Count]);
        for (var k = 0; k < fields.Count; k++)
        {
            var field = Field(fields[k]);
            Outlined[k] = field?.Outline ?? Definition.OutlineData;
            if (k + 1 < fields.Count)
            {
                Places[k + 1] = Places[k] + (Outlined[k] && (field?.Compact ?? Definition.CompactData) ? 0 : 1);
                Leaders[k + 1] = Places[k + 1] == Places[k] ? Leaders[k] : k + 1;
            }
        }
    }

    /// <summary>A field by its index; null for the values field.</summary>
    public FieldDefinition? Field(int index) => (uint)index < (uint)Definition.Fields.Count ? Definition.Fields[index] : null;

    /// <summary>The place of a field's label among the headers: the last of the header rows is that of the innermost column field.</summary>
    public int LabelRow(int level) => Data.Row - Math.Max(1, Definition.ColumnFields.Count) + level;

    public Line? RowLine(int row) => (uint)(row - Data.Row) < (uint)Rows.Length ? Rows[row - Data.Row] : null;

    public Line? ColumnLine(int column) => (uint)(column - Data.Column) < (uint)Columns.Length ? Columns[column - Data.Column] : null;

    /// <summary>
    /// The page field a cell above the table belongs to, by its place among them, -1 for none; <paramref name="second"/>
    /// says whether the cell is the one of what the filter shows, not that of its name.
    /// </summary>
    public static int Filter(PivotDefinition definition, RangeRef table, int row, int column, out bool second)
    {
        second = false;
        var (count, wrap) = (definition.PageFields.Count, definition.PageWrap);
        var (down, across) = (row - table.Row, column - table.Column);
        if (count == 0 || down < 0 || down >= definition.RowPageCount || across < 0 || across % 3 == 2)
            return -1;
        second = across % 3 == 1;
        across /= 3;
        // The filters stand below each other or beside each other, so many before the next column or row begins.
        var index = definition.PageOverThenDown ? down * (wrap > 0 ? wrap : count) + across : across * (wrap > 0 ? wrap : count) + down;
        return (definition.PageOverThenDown ? across : down) < (wrap > 0 ? wrap : count) && index < count ? index : -1;
    }

    static Line[] Read(PivotTable table, string name)
    {
        var main = table.Main;
        var lines = new List<Line>();
        foreach (var item in table.Root.Element(main + name)?.Elements(main + "i") ?? [])
        {
            var kind = (string?)item.Attribute("t") switch
            {
                null or "data" => Kind.Data,
                "grand" => Kind.Grand,
                "blank" => Kind.Blank,
                _ => Kind.Subtotal,
            };
            var first = PivotMarkup.Int(item, "r") ?? 0;
            int[] items = [.. item.Elements(main + "x").Select(x => PivotMarkup.Int(x, "v") ?? 0)];
            lines.Add(new Line(kind, first, first + items.Length - 1, items)
            {
                Data = PivotMarkup.Int(item, "i") ?? 0,
                Function = kind == Kind.Subtotal && (string?)item.Attribute("t") is { } type and not "default" ? PivotDefinition.SubtotalFunction(type) : null,
            });
        }
        return [.. lines];
    }
}
