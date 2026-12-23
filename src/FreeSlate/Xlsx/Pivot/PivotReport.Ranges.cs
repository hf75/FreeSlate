using Kind = FreeSlate.Xlsx.Painting.PivotFrame.Kind;

namespace FreeSlate.Xlsx.Pivot
{
    // The cells Excel names of a table, of its fields and of their items (measured: make p12, "ranges of a table …").
    sealed partial class PivotReport
    {
        /// <summary>The captions of the row fields and the labels below them.</summary>
        public RangeRef? RowRange => rows.Fields.Count == 0 ? null : new RangeRef(data.Row - 1, body.Column, body.LastRow, data.Column - 1);

        /// <summary>The captions of the column fields and the labels below them.</summary>
        public RangeRef? ColumnRange => columns.Fields.Count == 0 ? null : new RangeRef(body.Row, data.Column, data.Row - 1, body.LastColumn);

        public RangeRef DataRange => data;

        /// <summary>
        /// Where the names of the data fields stand: the column or the row of them where there are several, the cell in the
        /// corner where the one is named there; none for a table without column fields.
        /// </summary>
        public RangeRef? DataLabelRange =>
            definition.DataFields.Count == 0 ? null
            : rows.DataLevel >= 0 ? new RangeRef(data.Row - 1, body.Column + frame.Places[rows.DataLevel], body.LastRow, body.Column + frame.Places[rows.DataLevel])
            : columns.DataLevel is >= 0 and var level ? new RangeRef(frame.LabelRow(level), data.Column, frame.LabelRow(level), body.LastColumn)
            : columns.Fields.Count > 0 || definition.GridDropZones ? new RangeRef(body.First) : null;

        /// <summary>The lines of an axis before its grand totals.</summary>
        static int Own(Side side)
        {
            var count = side.Lines.Length;
            while (count > 0 && side.Lines[count - 1].Kind == Kind.Grand)
                count--;
            return count;
        }

        /// <summary>The values without the grand totals.</summary>
        RangeRef OwnData => new(data.Row, data.Column, data.Row + Own(rows) - 1, data.Column + Own(columns) - 1);

        /// <summary>The cells of lines of the rows or the columns, in the labels of a level or in the values without the other axis's grand totals.</summary>
        RangeRef Strip(Side side, int first, int last, int level = -1)
        {
            var own = OwnData;
            return side.Rows
                ? level >= 0 ? new RangeRef(data.Row + first, body.Column + frame.Places[level], data.Row + last, body.Column + frame.Places[level]) : own with { Row = data.Row + first, LastRow = data.Row + last }
                : level >= 0 ? new RangeRef(frame.LabelRow(level), data.Column + first, frame.LabelRow(level), data.Column + last) : own with { Column = data.Column + first, LastColumn = data.Column + last };
        }

        /// <summary>A field's caption, and the cells of its items' labels; of a filter what it shows. -2 is the field of the data fields.</summary>
        public (List<RangeRef> Labels, List<RangeRef> Data) FieldRanges(int field)
        {
            var (captions, cells) = (new List<RangeRef>(), new List<RangeRef>());
            if (rows.Fields.IndexOf(field) is >= 0 and var row)
            {
                captions.Add(new RangeRef(new CellRef(data.Row - 1, body.Column + frame.Places[row])));
                Add(cells, Strip(rows, 0, Own(rows) - 1, row));
            }
            else if (columns.Fields.IndexOf(field) is >= 0 and var column)
            {
                // The column fields in compact form share a caption; without a row of captions there is none.
                if (definition.FirstHeaderRow > 0)
                    captions.Add(new RangeRef(new CellRef(body.Row, data.Column + (frame.Field(columns.Fields[0])?.Compact ?? definition.CompactData ? 0 : column))));
                Add(cells, Strip(columns, 0, Own(columns) - 1, column));
            }
            else if (definition.PageFields.FindIndex(p => p.Field == field) is >= 0 and var page && FilterCell(page) is { } name)
            {
                captions.Add(new RangeRef(name));
                cells.Add(new RangeRef(name with { Column = name.Column + 1 }));
            }
            return (captions, cells);
        }

        /// <summary>
        /// The labels of an item, and its values without the grand totals: in compact form those of its own line, else those of
        /// all lines inside it but its total's. An item of a filter has the values of all of the table while the filter shows it.
        /// </summary>
        public (List<RangeRef> Labels, List<RangeRef> Data) ItemRanges(int field, int item)
        {
            var (names, cells) = (new List<RangeRef>(), new List<RangeRef>());
            var page = definition.PageFields.FindIndex(p => p.Field == field);
            if (page >= 0)
            {
                if (definition.PageFields[page].Item is var shown && (shown < 0 ? (uint)item < (uint)definition.Fields[field].Items.Count && !definition.Fields[field].Items[item].Hidden : shown == item))
                    Add(cells, OwnData);
                return (names, cells);
            }
            var side = rows.Fields.Contains(field) ? rows : columns;
            if (side.Fields.IndexOf(field) is >= 0 and var level)
                Lines(side, level, line => side.Paths[line][level] == item, names, cells);
            return (names, cells);
        }

        /// <summary>The name of a data field and its values without the grand totals.</summary>
        public (List<RangeRef> Labels, List<RangeRef> Data) DataFieldRanges(int index)
        {
            var (names, cells) = (new List<RangeRef>(), new List<RangeRef>());
            var side = rows.DataLevel >= 0 ? rows : columns.DataLevel >= 0 ? columns : null;
            if (side != null)
                Lines(side, side.DataLevel, line => side.Paths[line][side.DataLevel] == index, names, cells);
            else if (index == 0 && definition.DataFields.Count == 1)
            {
                names.Add(new RangeRef(ValuesCaption is { } caption && !definition.GridDropZones ? caption : body.First));
                Add(cells, OwnData);
            }
            return (names, cells);
        }

        /// <summary>Adds the runs of lines that show an item of a level, with their labels and their values.</summary>
        void Lines(Side side, int level, Func<int, bool> shows, List<RangeRef> names, List<RangeRef> cells)
        {
            var compact = side.Rows && (frame.Leaders[level] != level || level + 1 < side.Fields.Count && frame.Leaders[level + 1] == frame.Leaders[level]);
            bool Is(int line) => side.Lines[line].Kind is Kind.Data or Kind.Subtotal && side.Paths[line].Length > level && shows(line)
                && (compact ? side.Lines[line].Item(level) >= 0 : side.Lines[line].Kind == Kind.Data || side.Paths[line].Length > level + 1);
            for (var i = 0; i < side.Lines.Length; i++)
            {
                if (!Is(i))
                    continue;
                var first = i;
                while (!compact && i + 1 < side.Lines.Length && Is(i + 1) && side.Lines[i + 1].First > level)
                    i++;
                Add(names, Strip(side, first, i, level));
                Add(cells, Strip(side, first, i));
            }
        }
    }

    public sealed partial class PivotTable
    {
        /// <summary>The captions of the fields on the rows with the labels below them; null without a field there.</summary>
        public RangeRef? RowRange => new PivotReport(this).RowRange;

        /// <summary>The captions of the fields on the columns with the labels below them; null without a field there.</summary>
        public RangeRef? ColumnRange => new PivotReport(this).ColumnRange;

        /// <summary>The cells of the values, their totals included.</summary>
        public RangeRef DataRange => new PivotReport(this).DataRange;

        /// <summary>The cells with the names of the data fields: a row or column of labels where there are several, the corner where one is named there; else null.</summary>
        public RangeRef? DataLabelRange => new PivotReport(this).DataLabelRange;

        /// <summary>The cells of the filters above the table; null without one.</summary>
        public RangeRef? FilterRange => FilterCells.Aggregate((RangeRef?)null, (all, filter) => all is { } range
            ? new RangeRef(Math.Min(range.Row, filter.Row), Math.Min(range.Column, filter.Column), Math.Max(range.LastRow, filter.LastRow), Math.Max(range.LastColumn, filter.LastColumn)) : filter);
    }

    public sealed partial class PivotField
    {
        /// <summary>The cell with the field's caption, in compact form the one it shares with others; none where the table shows none.</summary>
        public IReadOnlyList<RangeRef> LabelRanges => new PivotReport(Table).FieldRanges(Index).Labels;

        /// <summary>The cells with the labels of the field's items, without the grand totals; of a filter the cell that says what it shows.</summary>
        public IReadOnlyList<RangeRef> DataRanges => new PivotReport(Table).FieldRanges(Index).Data;
    }

    public sealed partial class PivotItem
    {
        /// <summary>The cells with the item's label, once for each time the table shows it.</summary>
        public IReadOnlyList<RangeRef> LabelRanges => new PivotReport(Field.Table).ItemRanges(Field.Index, Place).Labels;

        /// <summary>The cells with the item's values, without the grand totals.</summary>
        public IReadOnlyList<RangeRef> DataRanges => new PivotReport(Field.Table).ItemRanges(Field.Index, Place).Data;
    }

    public sealed partial class PivotDataField
    {
        /// <summary>The cells that name the data field.</summary>
        public IReadOnlyList<RangeRef> LabelRanges => new PivotReport(Table).DataFieldRanges(Index).Labels;

        /// <summary>The cells of the data field's values, without the grand totals.</summary>
        public IReadOnlyList<RangeRef> DataRanges => new PivotReport(Table).DataFieldRanges(Index).Data;
    }
}
