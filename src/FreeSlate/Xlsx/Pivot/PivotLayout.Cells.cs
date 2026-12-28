using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// The place of a laid-out table on its sheet, its cells, and what its definition says of it (location, rowItems, colItems).
sealed partial class PivotLayout
{
    int top, left, firstHeaderRow, firstDataRow, firstDataColumn, pageRows, pageColumns;
    int[] labelColumns = [];

    /// <summary>The place of the table without its filters, as the definition gets it.</summary>
    internal RangeRef Location { get; private set; }

    void Geometry()
    {
        var location = definition.Location;
        (top, left) = (location.Row, location.Column);
        // The row fields' labels: a column for each field, but a field in compact form shares the next field's.
        var rowFields = Rows.Fields;
        labelColumns = new int[rowFields.Count];
        for (var k = 1; k < rowFields.Count; k++)
            labelColumns[k] = labelColumns[k - 1] + (Compact(Rows, k - 1) ? 0 : 1);
        // Without row fields a column holds the one data field's name, where there are column fields beside it; laid out the
        // classic way a table always has a column for labels (measured: make p12, "the classic layout …").
        firstDataColumn = rowFields.Count > 0 ? labelColumns[^1] + 1 : Classic || Columns.Fields.Count > 0 && dataCount == 1 ? 1 : 0;
        var columnFields = Columns.Fields;
        if (ClassicCorner)
            (firstHeaderRow, firstDataRow) = (2, 2);
        else if (columnFields.Count == 0)
            (firstHeaderRow, firstDataRow) = (1, 1);
        else if (columnFields is [-2] && definition.HideValuesRow && !Classic)
            (firstHeaderRow, firstDataRow) = (0, 1);
        // Without the captions of its fields a table has no row for them, unless the name of the one data field stands there (measured: vbaexcel3/27, Captions).
        else if (!definition.ShowHeaders && !Classic && (dataCount != 1 || rowFields.Count == 0))
            (firstHeaderRow, firstDataRow) = (0, columnFields.Count);
        else
            (firstHeaderRow, firstDataRow) = (1, 1 + columnFields.Count);
        // The filters stand above the table with a row between: where they have no room, the table moves down.
        (pageRows, pageColumns) = definition.FilterRoom;
        if (pageRows > 0 && top < pageRows + 1)
            top = pageRows + 1;
        var (rows, columns) = (firstDataRow + Room(Rows), firstDataColumn + Room(Columns));
        if (Empty && !Classic)
        {
            // A table with nothing in it yet keeps a place of 18 rows and 3 columns for its fields to come.
            (firstHeaderRow, firstDataRow, firstDataColumn) = definition.FiltersAlone ? (0, 0, 0) : (1, 1, 0);
            (rows, columns) = definition.FiltersAlone ? (1, 1) : (18, 3);
        }
        rows = Math.Max(rows, 1);
        columns = Math.Max(columns, 1);
        if (top + rows > Grid.Rows || left + Math.Max(columns, 3 * pageColumns - 1) > Grid.Columns)
            throw new InvalidOperationException($"The pivot table {definition.Name} does not fit on the sheet.");
        Location = new RangeRef(new CellRef(top, left), new CellRef(top + rows - 1, left + columns - 1));
    }

    /// <summary>
    /// Whether a table laid out from its definition would take just the cells it has, as one taken over from a file of
    /// another format may; its definition then gets the lines its cells show, else how many rows and columns of labels it
    /// has alone.
    /// </summary>
    internal static bool Fits(PivotTable table)
    {
        var place = table.Location;
        try
        {
            var layout = new PivotLayout(table);
            layout.Geometry();
            var fits = layout.Location == place;
            layout.Definition();
            if (!fits)
            {
                // What Excel has of a table it takes over: its place, without lines.
                table.Root.Element(table.Main + "location")!.SetAttributeValue("ref", place.ToMarkup());
                table.Root.Element(table.Main + "rowItems")?.Remove();
                table.Root.Element(table.Main + "colItems")?.Remove();
            }
            table.Changed();
            return fits;
        }
        catch (Exception e) when (e is InvalidOperationException or InvalidDataException or ArgumentException or NotSupportedException)
        {
            return false;
        }
    }

    /// <summary>Whether the table is laid out the classic way, with places on the sheet that fields can be dragged to (gridDropZones).</summary>
    bool Classic => definition.GridDropZones;

    /// <summary>
    /// Whether the table is laid out the classic way without column fields: the one data field's name then stands in a row
    /// of its own above the captions, where the column fields would go; the row is there without data fields, too (measured).
    /// </summary>
    bool ClassicCorner => Classic && Columns.Fields.Count == 0 && dataCount <= 1 && Rows.Fields.Count > 0;

    /// <summary>
    /// The rows or columns an axis's lines take: none for the one line of an axis without fields where there are no data
    /// fields; the classic layout keeps 13 rows or 6 columns for them (measured: A3:G16 with no field at all, A3:G8 for a
    /// field of three items on the rows, A3:E17 for it on the columns).
    /// </summary>
    int Room(Axis axis) => axis.Fields.Count > 0 || dataCount > 0 ? axis.Lines.Count : !Classic ? 0 : axis == Rows ? 13 : 6;

    /// <summary>Whether the table has neither data fields nor fields on rows or columns.</summary>
    bool Empty => dataCount == 0 && Rows.Fields.Count == 0 && Columns.Fields.Count == 0;

    List<(int Row, int Column, CellValue Value, int Style)> cells = [];

    /// <summary>The cells the table takes with its filters above it.</summary>
    RangeRef Taken => pageRows == 0 ? Location : new RangeRef(Location.Row - 1 - pageRows, Location.Column, Location.LastRow, Math.Max(Location.LastColumn, Location.Column + 3 * pageColumns - 2));

    /// <summary>The cells the table fills: its own, then of each filter its name and what it shows.</summary>
    List<RangeRef> Filled
    {
        get
        {
            var ranges = new List<RangeRef>();
            if (!definition.FiltersAlone)
                ranges.Add(Location);
            for (var j = 0; j < definition.PageFields.Count; j++)
            {
                var (row, column) = FilterCell(j);
                ranges.Add(new RangeRef(row, column, row, column + 1));
            }
            return ranges;
        }
    }

    /// <summary>The cell of a filter's name: the filters end a row above the table, each has two columns, and one lies between them.</summary>
    (int Row, int Column) FilterCell(int index)
    {
        var (down, across) = definition.FilterPlace(index);
        return (top - 1 - pageRows + down, left + 3 * across);
    }

    void Write()
    {
        // The new place may hold cells of its own, which the table writes over.
        if (!definition.FiltersAlone)
            table.Sheet.ClearPivotCells(Location);
        Pages();
        if (!Empty)
        {
            if (definition.MergeItem)
                Centered();
            Captions();
            RowLabels();
            ColumnLabels();
            foreach (var (row, column, value, style) in cells)
                Cell(row, column, value, style);
            if (definition.MergeItem)
                Editing.RangeEditor.AddMerges(table.Sheet, Merges());
        }
        Frame();
        Definition();
        if (!table.OnSheet)
        {
            KeepValues();
            table.Write();
            return;
        }
        table.Write();
        PivotFormats.Lay(table);
        PivotConditions.Lay(table);
        // Excel makes the table's columns as wide as they need whenever it lays the table out, unless told not to.
        if (table.AutoFit && !table.KeepsWidths && Editing.Refusals.Protection(table.Sheet) == null)
            table.Sheet.AutoFitColumns(Taken, Together, flat: definition.MergeItem, report: true);
    }

    /// <summary>
    /// The columns of a table are not all fitted each by itself. Where the labels of the row fields stand in columns of
    /// their own, only the last of these is fitted, the others keep their width; and unless the column fields are compact,
    /// the columns of innermost items beside each other, up to the next total, share the width the widest of them needs, the
    /// captions above them included; not so the items of a single field without a total behind them, which are fitted each by
    /// itself (measured: make p6, p7, p10 and p12, "widths without row totals …"). Compact ones share it where the values
    /// begin in the table's first column, with a total behind them (make p13, "columns and two data fields without rows").
    /// </summary>
    void Together(int[] needed)
    {
        Array.Clear(needed, 0, Math.Clamp(firstDataColumn - 1, 0, needed.Length));
        if (Empty || Columns.Fields.Count == 0 || (Compact(Columns, 0) ? firstDataColumn > 0 || Columns.Lines[^1].Type == "data" : Columns.Fields.Count == 1 && Columns.Lines[^1].Type == "data"))
            return;
        for (var j = 0; j < Columns.Lines.Count; j++)
        {
            var first = j;
            if (!Inner(j))
                continue;
            while (j + 1 < Columns.Lines.Count && Inner(j + 1))
                j++;
            var last = Math.Min(firstDataColumn + j, needed.Length - 1);
            var widest = 0;
            for (var c = firstDataColumn + first; c <= last; c++)
                widest = Math.Max(widest, needed[c]);
            for (var c = firstDataColumn + first; c <= last; c++)
                needed[c] = widest;
        }

        bool Inner(int line) => Columns.Lines[line].Type == "data" && Columns.Lines[line].Path.Count == Columns.Fields.Count;
    }

    // ------------------------------------------------------------------------------------------------------------
    // Cells

    Stylesheet Styles => book.Styles;

    /// <summary>How a text stands in its cell: as its kind does, on the left, in the middle, or in the middle of merged cells, where it wraps.</summary>
    enum Stand : byte { General, Left, Center, Merged }

    readonly Dictionary<(int Format, int Indent, Stand Stand, bool Button), int> styles = [];

    /// <summary>The format of a cell of the table: a number format, how its label stands, the button of a field.</summary>
    int Style(int numberFormat, Stand stand = Stand.General, int indent = 0, bool button = false)
    {
        if (!table.OnSheet)
            (stand, indent, button) = (Stand.General, 0, false);
        if (numberFormat == 0 && stand == Stand.General && !button)
            return 0;
        var key = (numberFormat, indent, stand, button);
        if (styles.TryGetValue(key, out var known))
            return known;
        // On top of what the workbook's default format says of the alignment.
        var own = Styles.CellFormat(0).Alignment;
        var alignment = stand switch
        {
            Stand.Left => own with { Horizontal = HorizontalAlignment.Left, Indent = Math.Min(indent, 250) },
            Stand.Center => own with { Horizontal = HorizontalAlignment.Center },
            Stand.Merged => own with { Horizontal = HorizontalAlignment.Center, Vertical = VerticalAlignment.Center, WrapText = true },
            _ => null,
        };
        var index = Styles.EnsureCellFormat(0, numberFormat, null, alignment, null);
        if (button)
            index = Styles.EnsurePivotButton(index, true);
        return styles[key] = index;
    }

    void Cell(int row, int column, CellValue value, int style = 0)
    {
        if ((uint)row >= Grid.Rows || (uint)column >= Grid.Columns)
            return;
        // An empty caption leaves the cell empty.
        if (value.IsText && value.Text.Length == 0)
            value = CellValue.Empty;
        table.Sheet.SetPivotCell(row, column, value, style);
    }

    /// <summary>The filters above the table: each field's caption with its button, and the item it shows.</summary>
    void Pages()
    {
        for (var j = 0; j < definition.PageFields.Count; j++)
        {
            var page = definition.PageFields[j];
            if ((uint)page.Field >= (uint)definition.Fields.Count)
                continue;
            var (row, left) = FilterCell(j);
            if (answers is ModelAnswers { View: var view } && j < view.Pages.Count)
            {
                // A filter of the data model has the name of its hierarchy, or the caption its field was given, and shows what the member chosen is
                // called; "All" in every language (measured).
                Cell(row, left, (view.Pages[j].Entry!.IsMade ? null : definition.Fields[page.Field].Caption) ?? view.Pages[j].Entry!.Caption, Style(0, button: true));
                Cell(row, left + 1, view.Pages[j].Shown(table.Workbook) is not { } shown ? words.MultipleItems : shown.Length > 0 ? shown : words.Blank);
                continue;
            }
            Cell(row, left, page.Caption ?? FieldCaption(page.Field), Style(0, button: true));
            var field = definition.Fields[page.Field];
            if (page.Item >= 0 && page.Item < field.Items.Count)
            {
                Shown(page.Item);
            }
            else
            {
                // A filter that hides items names the one it shows, or says that it shows several (where the table says so).
                var shown = new List<int>();
                var hides = false;
                for (var k = 0; k < field.Items.Count; k++)
                {
                    if (field.Items[k].Type != "data")
                        continue;
                    if (field.Items[k].Hidden)
                        hides = true;
                    else
                        shown.Add(k);
                }
                if (hides && shown.Count == 1 && field.MultipleItemSelectionAllowed)
                    Shown(shown[0]);
                else
                    Cell(row, left + 1, hides && definition.ShowMultipleLabel ? words.MultipleItems : words.All);
            }

            // A number or a date stands on the left like the names of other items ("a sheet for each item, names of all kinds": 5!B1).
            void Shown(int item)
            {
                var (value, format) = ItemLabel(page.Field, item);
                Cell(row, left + 1, value, Style(format, value.Kind == ValueKind.Number ? Stand.Left : Stand.General));
            }
        }
    }

    /// <summary>The captions above the labels: the row fields' and the column fields', and the data field's name in the corner.</summary>
    void Captions()
    {
        var headerRow = top + firstDataRow - 1;
        var stand = definition.MergeItem ? Stand.Center : Stand.General;
        var (button, plain) = (Style(0, stand, button: true), Style(0, stand));
        if (Rows.Fields.Count > 0 && definition.ShowHeaders)
        {
            var done = new HashSet<int>();
            // The first column is headed "Row Labels" where any field on the rows is compact (its own flag, whatever its
            // form; the values field counts not), every other column by the caption of its first field (measured: p077,
            // p081 to p083, and the corpus).
            var compact = AnyCompact;
            for (var k = 0; k < Rows.Fields.Count; k++)
            {
                if (!done.Add(labelColumns[k]))
                    continue;
                var text = labelColumns[k] == 0 && compact ? definition.RowHeaderCaption ?? words.RowLabels : FieldCaption(Rows.Fields[k]);
                Cell(headerRow, left + labelColumns[k], text, button);
            }
        }
        if (Columns.Fields.Count > 0 && firstHeaderRow > 0)
        {
            if (dataCount == 1 && (Rows.Fields.Count > 0 || Classic))
                Cell(top, left, DataName(0), button);
            if (definition.ShowHeaders)
            {
                if (Columns.LastReal < 0)
                    Cell(top, left + firstDataColumn, definition.DataCaption, button);
                else if (Compact(Columns, 0))
                    Cell(top, left + firstDataColumn, definition.ColumnHeaderCaption ?? words.ColumnLabels, button);
                else
                {
                    for (var k = 0; k < Columns.Fields.Count; k++)
                        Cell(top, left + firstDataColumn + k, FieldCaption(Columns.Fields[k]), button);
                }
            }
        }
        else if (Columns.Fields.Count == 0 && Classic && dataCount > 0)
        {
            if (dataCount == 1)
                Cell(top, left, DataName(0), button);
            Cell(headerRow, left + firstDataColumn, words.TotalColumn, plain);
        }
        else if (Columns.Fields.Count == 0 && dataCount == 1 && Rows.DataLevel < 0)
            Cell(top, left + firstDataColumn, DataName(0), plain);
    }

    /// <summary>Whether any field on the rows is compact by its own flag, whatever its form; the field of the data fields counts not.</summary>
    bool AnyCompact => Rows.Fields.Any(f => f >= 0 && definition.Fields[f].Compact);

    /// <summary>The labels of the rows: the items, the data fields' names, the captions of subtotals and grand totals.</summary>
    void RowLabels()
    {
        var step = definition.Indent + 1;
        // The first level whose labels a column holds: the levels after it in the same column are indented.
        var firstLevels = new Dictionary<int, int>();
        for (var k = 0; k < labelColumns.Length; k++)
            firstLevels.TryAdd(labelColumns[k], k);
        // Where one field on the rows is compact all labels stand on the left, also those in columns of their own (measured:
        // make p6 and p10, "the first field tabular alone", p077, p081 to p083).
        var onLeft = Rows.LastReal >= 0 ? AnyCompact : Rows.Fields.Count > 0 && Compact(Rows, 0);
        for (var i = 0; i < Rows.Lines.Count; i++)
        {
            var line = Rows.Lines[i];
            var row = top + firstDataRow + i;
            switch (line.Type)
            {
                case "blank":
                    if (onLeft)
                        Cell(row, left, CellValue.Empty, Style(0, Stand.Left));
                    else if (MergesRows)
                        Cell(row, left, CellValue.Empty, Style(0, Stand.Merged));
                    continue;
                case "grand":
                    Cell(row, left, GrandLabel(Rows, line), Label(0, FieldFormat(Rows.Fields[0])));
                    continue;
                case "data":
                    if (line.Path.Count == 0)
                    {
                        // The one line of a table without row fields: the data field's name where there is a column for it,
                        // in the classic layout, which names the data field in the corner, the word for a total.
                        if (firstDataColumn > 0 && dataCount > 0)
                            Cell(row, left, Classic ? words.TotalColumn : DataName(0), definition.MergeItem ? Style(0, Stand.Center) : 0);
                        continue;
                    }
                    Items(row, line, line.Path.Count);
                    continue;
                default:
                    var level = line.Path.Count - 1;
                    Items(row, line, level);
                    Cell(row, left + labelColumns[level], SubtotalLabel(Rows, line), Label(level, LineFormat(line)));
                    continue;
            }
        }

        // The labels of a line's items: those that begin with it, and where a field repeats its labels the others, too, on
        // the lines of the totals inside them as well (measured: make p8, "labels repeated all over").
        void Items(int row, Line line, int levels)
        {
            for (var s = 0; s < levels; s++)
            {
                var covered = s < line.Repeat || levels < line.Path.Count;
                if (covered && !Repeats(Rows, s))
                    continue;
                var (value, format) = StepLabel(line.Path[s]);
                Cell(row, left + labelColumns[s], value, Label(s, format, covered));
            }
        }

        int Label(int level, int format, bool covered = false)
        {
            var shared = InCompactColumn(level);
            var indent = shared ? (level - firstLevels[labelColumns[level]]) * step : 0;
            if (definition.MergeItem && !shared)
                return Style(format, covered || !MergesRows ? Stand.Center : Stand.Merged);
            return Style(format, onLeft || shared ? Stand.Left : Stand.General, indent);
        }
    }

    /// <summary>Whether a level's labels share their column with those of another one.</summary>
    bool InCompactColumn(int level) => Compact(Rows, level) || level > 0 && labelColumns[level - 1] == labelColumns[level];

    /// <summary>Whether the labels of a level are repeated on every line (fillDownLabels), as tabular and outline forms can.</summary>
    bool Repeats(Axis axis, int level) => axis.Fields[level] >= 0 && definition.Fields[axis.Fields[level]].RepeatLabels && !Compact(axis, level);

    /// <summary>The labels of the columns: a row of labels for each column field.</summary>
    void ColumnLabels()
    {
        var stand = definition.MergeItem ? Stand.Merged : Stand.General;
        for (var j = 0; j < Columns.Lines.Count; j++)
        {
            var line = Columns.Lines[j];
            var column = left + firstDataColumn + j;
            switch (line.Type)
            {
                case "blank":
                    continue;
                case "grand":
                    Cell(top + firstHeaderRow, column, GrandLabel(Columns, line), Style(FieldFormat(Columns.Fields[0]), stand));
                    continue;
                case "data":
                    Items(line, column, line.Path.Count);
                    continue;
                default:
                    Items(line, column, line.Path.Count - 1);
                    Cell(top + firstHeaderRow + line.Path.Count - 1, column, SubtotalLabel(Columns, line), Style(LineFormat(line), stand));
                    continue;
            }
        }

        void Items(Line line, int column, int levels)
        {
            for (var s = 0; s < levels; s++)
            {
                var covered = s < line.Repeat || levels < line.Path.Count;
                if (covered && !Repeats(Columns, s))
                    continue;
                var (value, format) = StepLabel(line.Path[s]);
                Cell(top + firstHeaderRow + s, column, value, Style(format, covered && stand == Stand.Merged ? Stand.Center : stand));
            }
        }
    }

    /// <summary>The cells of the values: where, what and in which format.</summary>
    List<(int Row, int Column, CellValue Value, int Style)> ValueCells()
    {
        var cells = new List<(int Row, int Column, CellValue Value, int Style)>();
        if (dataCount == 0 || Empty)
            return cells;
        var formats = definition.DataFields.Select(d => Style(d.NumberFormatId ?? 0)).ToArray();
        for (var i = 0; i < Rows.Lines.Count; i++)
        {
            var rowLine = Rows.Lines[i];
            if (!rowLine.Values)
                continue;
            for (var j = 0; j < Columns.Lines.Count; j++)
            {
                var columnLine = Columns.Lines[j];
                if (!columnLine.Values)
                    continue;
                var d = Rows.DataLevel >= 0 ? rowLine.Data : Columns.DataLevel >= 0 ? columnLine.Data : 0;
                if ((uint)d >= (uint)dataCount)
                    continue;
                var value = Value(rowLine, columnLine, d);
                var format = formats[d];
                if (answers != null && definition.DataFields[d].NumberFormatId == null && answers.Format(rowLine.Node, columnLine.Node, d) is { } own)
                    format = Style(own);
                if (value.IsEmpty)
                {
                    if (definition.ShowMissing && definition.MissingCaption is { Length: > 0 } missing)
                        value = Caption(missing);
                    else if (!definition.ShowMissing)
                        value = 0;
                    // A cell without a value has the data field's number format all the same (measured with the corpus).
                    else if (format == 0)
                        continue;
                }
                else if (value.IsError && definition.ShowError && definition.ErrorCaption != null)
                    value = Caption(definition.ErrorCaption);
                cells.Add((top + firstDataRow + i, left + firstDataColumn + j, value, format));
            }
        }
        return cells;
    }

    /// <summary>A caption the table shows in place of a value: a number where it is a whole one, 0 for a lone minus sign, else the text (measured: vbaexcel3/27, Captions).</summary>
    static CellValue Caption(string text) =>
        text.Trim() is "-" ? 0 : long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : text;

    // ------------------------------------------------------------------------------------------------------------
    // Values

    readonly Dictionary<(int Row, int Column, int Field), PivotAccumulator> combined = [];

    /// <summary>Whether every data field counts.</summary>
    bool onlyCounts;

    /// <summary>The value of a cell: the data field's summary where its row and column meet, shown as the data field says.</summary>
    CellValue Value(Line row, Line column, int d)
    {
        if (answers != null)
            return answers.Value(this, row, column, d);
        var data = definition.DataFields[d];
        CellValue value;
        var own = row.Function ?? column.Function;
        if ((uint)data.Field < (uint)cacheFields.Count && cacheFields[data.Field].IsCalculated)
            value = Calculated(row.Node, column.Node, data.Field);
        else if (itemFormulas.Count > 0)
            value = ItemsValue(row.Node, column.Node, d);
        else if (own != null)
        {
            var gathered = Gathered(row.Node, column.Node, data.Field);
            gathered.Merged = true;
            value = gathered.Result(own.Value, onlyCounts);
        }
        else
            value = Combined(row.Node, column.Node, data.Field).Result(data.Function, onlyCounts);
        return data.ShowAs == PivotShowAs.Normal ? value : Shown(row.Node, column.Node, d, value);
    }

    /// <summary>The values of the records of a row's and a column's items: those of the items inside them combined, in the order they are shown.</summary>
    PivotAccumulator Combined(Node row, Node column, int field)
    {
        var key = (row.Id, column.Id, field);
        if (combined.TryGetValue(key, out var known))
            return known;
        var result = new PivotAccumulator();
        if (row.Children.Count > 0)
        {
            foreach (var child in row.Children)
                result.Merge(Combined(child, column, field));
        }
        else if (column.Children.Count > 0)
        {
            foreach (var child in column.Children)
                result.Merge(Combined(row, child, field));
        }
        else
        {
            foreach (var r in Intersect(row.Records, column.Records))
                result.Add(Value(r, field));
        }
        combined[key] = result;
        return result;
    }

    /// <summary>The values of the records of a row's and a column's items gathered one by one, item by item as they are shown (a subtotal of its own function).</summary>
    PivotAccumulator Gathered(Node row, Node column, int field)
    {
        var result = new PivotAccumulator();
        void Visit(Node node)
        {
            if (node.Children.Count == 0)
            {
                foreach (var r in Intersect(node.Records, column.Records))
                    result.Add(Value(r, field));
            }
            else
            {
                foreach (var child in node.Children)
                    Visit(child);
            }
        }
        Visit(row);
        return result;
    }

    /// <summary>The records two sorted lists have in common, in their order.</summary>
    static IEnumerable<int> Intersect(List<int> a, List<int> b)
    {
        if (ReferenceEquals(a, b))
        {
            foreach (var r in a)
                yield return r;
            yield break;
        }
        var (i, j) = (0, 0);
        while (i < a.Count && j < b.Count)
        {
            if (a[i] < b[j])
                i++;
            else if (a[i] > b[j])
                j++;
            else
            {
                yield return a[i];
                i++;
                j++;
            }
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Labels

    string FieldCaption(int field) =>
        field < 0 ? definition.DataCaption : definition.Fields[field].Caption ?? (field < cacheFields.Count ? cacheFields[field].Caption : "");

    string DataName(int d) => (uint)d < (uint)dataCount ? definition.DataFields[d].Name : "";

    (CellValue Value, int Format) StepLabel(Step step) =>
        step.Node is { } node ? ItemLabel(node.Field, node.Place) : (DataName(step.Data), 0);

    /// <summary>
    /// An item's label: its caption, or its value. The labels of a field, its subtotals' and the grand total's beside
    /// them are shown in the field's number format (pivotField numFmtId); a date without one as a date, a time or both.
    /// </summary>
    (CellValue Value, int Format) ItemLabel(int field, int place)
    {
        var item = definition.Fields[field].Items[place];
        var own = FieldFormat(field);
        if ((item.Caption ?? cacheFields[field].ItemCaption(item.Index)) is { } caption)
            return (caption, own);
        var value = ItemValue(field, item);
        return value.Kind switch
        {
            PivotValueKind.Text => (value.Text, own),
            PivotValueKind.Number => (value.Number, own),
            PivotValueKind.Date => (value.Number, own > 0 ? own : PivotText.DateFormat(value.Number)),
            PivotValueKind.Logical => (book.Culture.Logical(value.Logical), own),
            PivotValueKind.Error => (book.Culture.ErrorText(value.Error), own),
            _ => (words.Blank, own),
        };
    }

    /// <summary>The number format of a field's labels; 0 for the values field and a field without one.</summary>
    int FieldFormat(int field) => field >= 0 && field < definition.Fields.Count ? definition.Fields[field].NumberFormatId ?? 0 : 0;

    PivotValue ItemValue(int field, ItemDefinition item)
    {
        var items = cacheFields[field].TableItems;
        return (uint)item.Index < (uint)items.Count ? items[item.Index] : PivotValue.Missing;
    }

    /// <summary>An item's label as text, as the captions of its subtotals show it.</summary>
    string ItemText(Node node)
    {
        var item = definition.Fields[node.Field].Items[node.Place];
        if ((item.Caption ?? cacheFields[node.Field].ItemCaption(item.Index)) is { } caption)
            return caption;
        var value = ItemValue(node.Field, item);
        return value.Kind == PivotValueKind.Missing ? words.Blank
            : PivotText.Label(value, book, FieldFormat(node.Field));
    }

    /// <summary>The number format of a subtotal's label: that of the field whose item it sums up.</summary>
    int LineFormat(Line line) => line.Path.Count > 0 && line.Path[^1].Node is { } node ? FieldFormat(node.Field) : 0;

    string SubtotalLabel(Axis axis, Line line)
    {
        var node = line.Path[^1].Node;
        var item = node != null ? ItemText(node) : DataName(line.Path[^1].Data);
        var dataBelow = axis.DataLevel > line.Path.Count - 1 && line.Data >= 0;
        if (line.Function is { } function)
        {
            // With several data fields the label names the data field's source, not its caption (measured: p179, p187).
            var source = line.Data >= 0 ? definition.DataFields[line.Data].Field : -1;
            return $"{item} {(source < 0 ? words.Function(function) : words.Caption(function, source < cacheFields.Count ? cacheFields[source].Caption : ""))}";
        }
        if (dataBelow)
            return $"{item} {DataName(line.Data)}";
        // A caption of the field's own takes the place of the whole label, a "?" in it that of the item (measured: make p8, "the name of subtotals …").
        return node != null && definition.Fields[node.Field].SubtotalCaption is { Length: > 0 } caption ? caption.Replace("?", item, StringComparison.Ordinal) : words.Total(item);
    }

    string GrandLabel(Axis axis, Line line) =>
        axis.DataLevel >= 0 && line.Data >= 0 ? words.DataTotal(DataName(line.Data)) : definition.GrandTotalCaption ?? words.GrandTotal;

    // ------------------------------------------------------------------------------------------------------------
    // The definition

    /// <summary>Writes what the layout says into the definition: the place of the table and the lines of its axes.</summary>
    void Definition()
    {
        var root = table.Root;
        var main = root.Name.Namespace;
        var location = PivotMarkup.Child(root, "location", PivotMarkup.TableOrder);
        location.SetAttributeValue("ref", Location.ToString());
        location.SetAttributeValue("firstHeaderRow", PivotMarkup.Text(firstHeaderRow));
        location.SetAttributeValue("firstDataRow", PivotMarkup.Text(firstDataRow));
        location.SetAttributeValue("firstDataCol", PivotMarkup.Text(firstDataColumn));
        if (pageRows > 0)
        {
            location.SetAttributeValue("rowPageCount", PivotMarkup.Text(pageRows));
            location.SetAttributeValue("colPageCount", PivotMarkup.Text(pageColumns));
        }
        else
        {
            location.SetAttributeValue("rowPageCount", null);
            location.SetAttributeValue("colPageCount", null);
        }
        // A table on the data model without values has no lines on an axis nothing stands on (measured: make 41, "no value").
        var bare = answers is ModelAnswers && dataCount == 0;
        Items(root, "rowItems", bare && Rows.Fields.Count == 0 ? [] : Rows.Lines);
        Items(root, "colItems", bare && Columns.Fields.Count == 0 ? [] : Columns.Lines);
    }

    static void Items(XElement root, string name, List<Line> lines)
    {
        var main = root.Name.Namespace;
        if (lines.Count == 0)
        {
            root.Element(main + name)?.Remove();
            return;
        }
        var list = new XElement(main + name, new XAttribute("count", lines.Count));
        foreach (var line in lines)
        {
            var i = new XElement(main + "i");
            if (line.Type != "data")
                i.SetAttributeValue("t", line.Type);
            if (line.Repeat > 0)
                i.SetAttributeValue("r", PivotMarkup.Text(line.Repeat));
            if (line.Data > 0)
                i.SetAttributeValue("i", PivotMarkup.Text(line.Data));
            foreach (var x in line.X)
                i.Add(x == 0 ? new XElement(main + "x") : new XElement(main + "x", new XAttribute("v", x)));
            list.Add(i);
        }
        PivotMarkup.Replace(root, name, list, PivotMarkup.TableOrder);
    }
}
