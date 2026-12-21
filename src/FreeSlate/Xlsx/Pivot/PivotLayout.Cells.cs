using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Pivot;

// The place of a laid-out table on its sheet, its cells, and what its definition says of it (location, rowItems, colItems).
sealed partial class PivotLayout
{
    int top, left, firstHeaderRow, firstDataRow, firstDataColumn, pageRows;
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
        firstDataColumn = rowFields.Count > 0 ? labelColumns[^1] + 1 : Columns.Fields.Count > 0 ? 1 : 0;
        var columnFields = Columns.Fields;
        if (columnFields.Count == 0)
            (firstHeaderRow, firstDataRow) = (1, 1);
        else if (columnFields is [-2] && definition.HideValuesRow)
            (firstHeaderRow, firstDataRow) = (0, 1);
        else
            (firstHeaderRow, firstDataRow) = (1, 1 + columnFields.Count);
        // The filters stand above the table with a row between: where they have no room, the table moves down.
        pageRows = definition.PageFields.Count;
        if (pageRows > 0 && top < pageRows + 1)
            top = pageRows + 1;
        var (rows, columns) = (firstDataRow + Rows.Lines.Count, firstDataColumn + Columns.Lines.Count);
        if (Empty)
        {
            // A table with nothing in it yet keeps a place of 18 rows and 3 columns for its fields to come.
            (firstHeaderRow, firstDataRow, firstDataColumn) = (1, 1, 0);
            (rows, columns) = (18, 3);
        }
        rows = Math.Max(rows, 1);
        columns = Math.Max(columns, 1);
        if (top + rows > Grid.Rows || left + columns > Grid.Columns)
            throw new InvalidOperationException($"The pivot table {definition.Name} does not fit on the sheet.");
        Location = new RangeRef(new CellRef(top, left), new CellRef(top + rows - 1, left + columns - 1));
    }

    /// <summary>Whether the table has neither data fields nor fields on rows or columns.</summary>
    bool Empty => dataCount == 0 && Rows.Fields.Count == 0 && Columns.Fields.Count == 0;

    void Write()
    {
        var sheet = table.Sheet;
        var before = table.TableRange;
        Geometry();
        sheet.ClearPivotCells(before);
        Pages();
        if (!Empty)
        {
            Captions();
            RowLabels();
            ColumnLabels();
            Values();
        }
        Definition();
        table.Write();
    }

    // ------------------------------------------------------------------------------------------------------------
    // Cells

    Stylesheet Styles => book.Styles;

    readonly Dictionary<(int Format, int Indent, bool Left, bool Button), int> styles = [];

    /// <summary>The format of a cell of the table: a number format, the alignment of compact labels, the button of a field.</summary>
    int Style(int numberFormat, bool left = false, int indent = 0, bool button = false)
    {
        if (numberFormat == 0 && !left && indent == 0 && !button)
            return 0;
        var key = (numberFormat, indent, left, button);
        if (styles.TryGetValue(key, out var known))
            return known;
        var alignment = left || indent > 0 ? new CellAlignment { Horizontal = HorizontalAlignment.Left, Indent = Math.Min(indent, 250) } : null;
        var index = Styles.EnsureCellFormat(0, numberFormat, null, alignment, null);
        if (button)
            index = Styles.EnsurePivotButton(index, true);
        return styles[key] = index;
    }

    void Cell(int row, int column, CellValue value, int style = 0)
    {
        if ((uint)row >= Grid.Rows || (uint)column >= Grid.Columns)
            return;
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
            var row = top - 1 - pageRows + j;
            if (row < 0)
                continue;
            Cell(row, left, page.Caption ?? FieldCaption(page.Field), Style(0, button: true));
            var field = definition.Fields[page.Field];
            if (page.Item >= 0 && page.Item < field.Items.Count)
            {
                var (value, format) = ItemLabel(page.Field, page.Item);
                Cell(row, left + 1, value, Style(format));
            }
            else
                Cell(row, left + 1, field.Items.Any(i => i.Type == "data" && i.Hidden) ? words.MultipleItems : words.All);
        }
    }

    /// <summary>The captions above the labels: the row fields' and the column fields', and the data field's name in the corner.</summary>
    void Captions()
    {
        var headerRow = top + firstDataRow - 1;
        var button = Style(0, button: true);
        if (Rows.Fields.Count > 0 && definition.ShowHeaders)
        {
            var done = new HashSet<int>();
            for (var k = 0; k < Rows.Fields.Count; k++)
            {
                if (!done.Add(labelColumns[k]))
                    continue;
                var text = Compact(Rows, k) ? definition.RowHeaderCaption ?? words.RowLabels : FieldCaption(Rows.Fields[k]);
                Cell(headerRow, left + labelColumns[k], text, button);
            }
        }
        if (Columns.Fields.Count > 0 && firstHeaderRow > 0)
        {
            if (dataCount == 1 && Rows.Fields.Count > 0)
                Cell(top, left, DataName(0), button);
            if (definition.ShowHeaders)
            {
                if (Compact(Columns, 0))
                    Cell(top, left + firstDataColumn, definition.ColumnHeaderCaption ?? words.ColumnLabels, button);
                else
                {
                    for (var k = 0; k < Columns.Fields.Count; k++)
                        Cell(top, left + firstDataColumn + k, FieldCaption(Columns.Fields[k]), button);
                }
            }
        }
        else if (Columns.Fields.Count == 0 && dataCount == 1 && Rows.DataLevel < 0)
            Cell(top, left + firstDataColumn, DataName(0));
    }

    /// <summary>The labels of the rows: the items, the data fields' names, the captions of subtotals and grand totals.</summary>
    void RowLabels()
    {
        var step = definition.Indent + 1;
        // The first level whose labels a column holds: the levels after it in the same column are indented.
        var firstLevels = new Dictionary<int, int>();
        for (var k = 0; k < labelColumns.Length; k++)
            firstLevels.TryAdd(labelColumns[k], k);
        bool InCompactColumn(int level) => Compact(Rows, level) || level > 0 && labelColumns[level - 1] == labelColumns[level];
        for (var i = 0; i < Rows.Lines.Count; i++)
        {
            var line = Rows.Lines[i];
            var row = top + firstDataRow + i;
            switch (line.Type)
            {
                case "blank":
                    continue;
                case "grand":
                    Cell(row, left, GrandLabel(Rows, line));
                    continue;
                case "data":
                    if (line.Path.Count == 0)
                    {
                        // The one line of a table without row fields: the data field's name where there is a column for it.
                        if (firstDataColumn > 0 && dataCount == 1)
                            Cell(row, left, DataName(0));
                        continue;
                    }
                    for (var s = 0; s < line.Path.Count; s++)
                    {
                        if (s < line.Repeat && !Repeats(Rows, s))
                            continue;
                        var column = labelColumns[s];
                        var compact = InCompactColumn(s);
                        var indent = compact ? (s - firstLevels[column]) * step : 0;
                        var (value, format) = StepLabel(line.Path[s]);
                        Cell(row, left + column, value, Style(format, left: compact, indent: indent));
                    }
                    continue;
                default:
                    var level = line.Path.Count - 1;
                    var at = labelColumns[level];
                    var inCompact = InCompactColumn(level);
                    Cell(row, left + at, SubtotalLabel(Rows, line), Style(0, left: inCompact, indent: inCompact ? (level - firstLevels[at]) * step : 0));
                    continue;
            }
        }
    }

    /// <summary>Whether the labels of a level are repeated on every line (fillDownLabels), as tabular and outline forms can.</summary>
    bool Repeats(Axis axis, int level) => axis.Fields[level] >= 0 && definition.Fields[axis.Fields[level]].RepeatLabels && !Compact(axis, level);

    /// <summary>The labels of the columns: a row of labels for each column field.</summary>
    void ColumnLabels()
    {
        for (var j = 0; j < Columns.Lines.Count; j++)
        {
            var line = Columns.Lines[j];
            var column = left + firstDataColumn + j;
            switch (line.Type)
            {
                case "blank":
                    continue;
                case "grand":
                    Cell(top + firstHeaderRow, column, GrandLabel(Columns, line));
                    continue;
                case "data":
                    for (var s = line.Repeat; s < line.Path.Count; s++)
                    {
                        var (value, format) = StepLabel(line.Path[s]);
                        Cell(top + firstHeaderRow + s, column, value, Style(format));
                    }
                    continue;
                default:
                    Cell(top + firstHeaderRow + line.Path.Count - 1, column, SubtotalLabel(Columns, line));
                    continue;
            }
        }
    }

    void Values()
    {
        if (dataCount == 0)
            return;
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
                if (value.IsEmpty)
                {
                    if (definition.ShowMissing && definition.MissingCaption is { Length: > 0 } missing)
                        value = Caption(missing);
                    else
                        continue;
                }
                else if (value.IsError && definition.ShowError && definition.ErrorCaption != null)
                    value = Caption(definition.ErrorCaption);
                Cell(top + firstDataRow + i, left + firstDataColumn + j, value, formats[d]);
            }
        }
    }

    /// <summary>A caption the table shows in place of a value: a number where it reads as one, else the text.</summary>
    static CellValue Caption(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : text;

    // ------------------------------------------------------------------------------------------------------------
    // Values

    readonly Dictionary<(int Row, int Column, int Field), PivotAccumulator> combined = [];

    CellValue Value(Line row, Line column, int d)
    {
        var data = definition.DataFields[d];
        var own = row.Function ?? column.Function;
        var accumulator = own != null ? Gathered(row.Node, column.Node, data.Field) : Combined(row.Node, column.Node, data.Field);
        return accumulator.Result(own ?? data.Function);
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
        field < 0 ? definition.DataCaption : definition.Fields[field].Caption ?? (field < cacheFields.Count ? cacheFields[field].Name : "");

    string DataName(int d) => (uint)d < (uint)dataCount ? definition.DataFields[d].Name : "";

    (CellValue Value, int Format) StepLabel(Step step) =>
        step.Node is { } node ? ItemLabel(node.Field, node.Place) : (DataName(step.Data), 0);

    /// <summary>An item's label: its caption, or its value with the number format a date or a number of the field is shown in.</summary>
    (CellValue Value, int Format) ItemLabel(int field, int place)
    {
        var item = definition.Fields[field].Items[place];
        if (item.Caption != null)
            return (item.Caption, 0);
        var value = ItemValue(field, item);
        var format = cacheFields[field].NumberFormatId;
        return value.Kind switch
        {
            PivotValueKind.Text => (value.Text, 0),
            PivotValueKind.Number => (value.Number, format),
            PivotValueKind.Date => (value.Number, format != 0 ? format : 14),
            PivotValueKind.Logical => (book.Culture.Logical(value.Logical), 0),
            PivotValueKind.Error => (book.Culture.ErrorText(value.Error), 0),
            _ => (words.Blank, 0),
        };
    }

    PivotValue ItemValue(int field, ItemDefinition item)
    {
        var items = cacheFields[field].TableItems;
        return (uint)item.Index < (uint)items.Count ? items[item.Index] : PivotValue.Missing;
    }

    /// <summary>An item's label as text, as the captions of its subtotals show it.</summary>
    string ItemText(Node node)
    {
        var item = definition.Fields[node.Field].Items[node.Place];
        if (item.Caption != null)
            return item.Caption;
        var value = ItemValue(node.Field, item);
        return value.Kind == PivotValueKind.Missing ? words.Blank : PivotText.Label(value, book, cacheFields[node.Field].NumberFormatId);
    }

    string SubtotalLabel(Axis axis, Line line)
    {
        var node = line.Path[^1].Node;
        var item = node != null ? ItemText(node) : DataName(line.Path[^1].Data);
        var dataBelow = axis.DataLevel > line.Path.Count - 1 && line.Data >= 0;
        if (line.Function is { } function)
            return dataBelow ? $"{item} {words.Function(function)} {DataName(line.Data)}" : $"{item} {words.Function(function)}";
        return dataBelow ? $"{item} {DataName(line.Data)}" : words.Total(item);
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
            location.SetAttributeValue("colPageCount", "1");
        }
        else
        {
            location.SetAttributeValue("rowPageCount", null);
            location.SetAttributeValue("colPageCount", null);
        }
        Items(root, "rowItems", Rows.Lines);
        Items(root, "colItems", Columns.Lines);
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
