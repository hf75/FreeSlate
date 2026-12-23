using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Printing;

/// <summary>A label a page repeats in an empty cell of a pivot table: the cell it stands in, and whether the text keeps the room of the button that is not repeated.</summary>
readonly record struct RepeatedLabel(int Row, int Column, bool Inset);

/// <summary>
/// What the pivot tables of a sheet make of the pages it is printed on, as Excel's PDFs show it
/// (tests/corpus/xlsx/print/c-pivotprint, c-pivotpages, c-pivotbreaks):
/// <list type="bullet">
/// <item>Where a field of the rows asks for page breaks, a page ends after each of its items: after its total and blank line,
/// the last item's after the totals around it; also on a sheet fitted to pages, whose scale does not count them. An item that
/// takes a single row ends no page, and none ends after it in the whole table, for other fields neither: so the innermost
/// field breaks nothing, a closed item or one with a single line inside it ends the breaks. Fields of the columns break
/// nothing. A break directly below another table's is left out; one directly below or above a break by hand is not.</item>
/// <item>Where a page begins inside an item, its first row shows the labels of the items it goes on with, each in its own
/// column and in that cell's format: set in as beside the button, but at the cell's edge in the row of a total and in a
/// blank one. Labels that share their column with those of the next field (the compact form) are not repeated. On pages to
/// the right the first column shows the labels of the column fields' items so, in every form and always at the edge.
/// Labels that are merged are not repeated, their text is cut.</item>
/// <item>A table whose headers are print titles gives the sheet the rows from its first filter to its headers and the
/// columns of its labels as titles, where the sheet has none of its own. Excel does so only for tables laid out since the
/// file was opened: one that opens a file and prints it repeats nothing.</item>
/// </list>
/// </summary>
sealed class PivotPages
{
    readonly List<PivotFrame> frames = [];

    /// <summary>The rows that begin a page, in order.</summary>
    public List<int> Breaks { get; } = [];

    /// <summary>The titles a table gives the sheet, where the sheet has none.</summary>
    public (int First, int Last)? TitleRows { get; }
    public (int First, int Last)? TitleColumns { get; }

    public PivotPages(Worksheet sheet)
    {
        foreach (var table in sheet.PivotTables)
        {
            var definition = table.Definition;
            if (definition.IsEmpty)
                continue;
            var frame = new PivotFrame(table);
            if (definition.ItemPrintTitles && !definition.MergeItem)
                frames.Add(frame);
            Break(frame, [.. Enumerable.Range(0, definition.RowFields.Count).Where(k => frame.Field(definition.RowFields[k]) is { InsertPageBreak: true })]);
            if (TitleRows == null && definition.FieldPrintTitles && sheet.Workbook.WasLaidOut(table))
            {
                TitleRows = (table.TableRange.Row, frame.Data.Row - 1);
                TitleColumns = (frame.Body.Column, frame.Data.Column - 1);
            }
        }
        Breaks.Sort();
        var before = -2;
        Breaks.RemoveAll(row =>
        {
            if (row <= before + 1)
                return true;
            before = row;
            return false;
        });
    }

    /// <summary>The breaks of a table: before each line that ends an item of the fields of some levels, until one of them took a single row.</summary>
    void Break(PivotFrame frame, List<int> levels)
    {
        // Where the item of each level began; -1 where none is shown.
        var begun = levels.ConvertAll(_ => -1);
        for (var i = 0; i < frame.Rows.Length; i++)
        {
            var line = frame.Rows[i];
            if (line.Kind != PivotFrame.Kind.Data)
                continue;
            var ends = false;
            for (var k = 0; k < levels.Count; k++)
            {
                if (line.First > levels[k])
                    continue;
                if (begun[k] >= 0)
                {
                    if (i - begun[k] == 1)
                        return;
                    ends = true;
                }
                begun[k] = line.Level >= levels[k] ? i : -1;
            }
            if (ends)
                Breaks.Add(frame.Data.Row + i);
        }
    }

    /// <summary>The labels a page repeats, by the cells they are shown in; null for none.</summary>
    public Dictionary<(int Row, int Column), RepeatedLabel>? Labels(PrintPage page)
    {
        Dictionary<(int, int), RepeatedLabel>? labels = null;
        foreach (var frame in frames)
        {
            var (fields, print) = (frame.Definition.RowFields, page.Sheet);
            var row = First(page.Rows, frame.Data.Row, frame.Rows.Length, print.RowHeight);
            if (row > frame.Data.Row)
            {
                var line = frame.Rows[row - frame.Data.Row];
                for (var level = 0; level < Math.Min(line.First, fields.Count); level++)
                {
                    if ((level + 1 == fields.Count || frame.Places[level + 1] != frame.Places[level]) && Begin(frame.Rows, row - frame.Data.Row, level) is >= 0 and var from)
                        Add(row, frame.Body.Column + frame.Places[level], new RepeatedLabel(frame.Data.Row + from, frame.Body.Column + frame.Places[level], line.Kind == PivotFrame.Kind.Data));
                }
            }
            var column = First(page.Columns, frame.Data.Column, frame.Columns.Length, print.ColumnWidth);
            if (column > frame.Data.Column)
            {
                var line = frame.Columns[column - frame.Data.Column];
                for (var level = 0; level < Math.Min(line.First, frame.Definition.ColumnFields.Count); level++)
                {
                    if (Begin(frame.Columns, column - frame.Data.Column, level) is >= 0 and var from)
                        Add(frame.LabelRow(level), column, new RepeatedLabel(frame.LabelRow(level), frame.Data.Column + from, false));
                }
            }
        }
        return labels;

        void Add(int row, int column, RepeatedLabel label) => (labels ??= [])[(row, column)] = label;
    }

    /// <summary>The first row or column of a page that shows something of a table's lines; -1 for none.</summary>
    static int First(Span span, int from, int count, Func<int, int> size)
    {
        for (var i = Math.Max(span.First, from); i <= span.Last && i < from + count; i++)
        {
            if (size(i) > 0)
                return i;
        }
        return -1;
    }

    /// <summary>The line that begins the item of a level that a line belongs to; -1 for none.</summary>
    static int Begin(PivotFrame.Line[] lines, int at, int level)
    {
        while (--at >= 0)
        {
            if (lines[at].Kind == PivotFrame.Kind.Data && lines[at].First <= level)
                return lines[at].Level >= level ? at : -1;
        }
        return -1;
    }
}
