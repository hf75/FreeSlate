using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Pivot;

// The labels of a table that merges and centers them ("Merge and center cells with labels", mergeItem): measured with the
// blocks "labels merged …" of tests/corpus/xlsx/questions/make, p8 and p12.
sealed partial class PivotLayout
{
    /// <summary>
    /// Has the cells of the header and of the label columns stand in the middle, those without a label too; the labels are
    /// written over them. Compact labels stay on the left.
    /// </summary>
    void Centered()
    {
        var style = Style(0, Stand.Center);
        for (var row = top; row < top + firstDataRow; row++)
        {
            for (var column = left; column <= Location.LastColumn; column++)
                Cell(row, column, CellValue.Empty, style);
        }
        for (var level = 0; level < labelColumns.Length; level++)
        {
            if (InCompactColumn(level))
                continue;
            for (var row = top + firstDataRow; row <= Location.LastRow; row++)
                Cell(row, left + labelColumns[level], CellValue.Empty, style);
        }
    }

    /// <summary>
    /// The cells that are merged: an outer item's label with the cells below it on the lines of the items inside it, and
    /// that of a total or of a closed item with those beside it, in the columns of the fields inside. On the rows so in
    /// tabular form only, on the columns in every form.
    /// </summary>
    List<RangeRef> Merges()
    {
        var merges = new List<RangeRef>();
        Merge(Rows, level => !Outline(Rows, level), (line, level, lines) =>
            new RangeRef(top + firstDataRow + line, left + labelColumns[level], top + firstDataRow + line + lines - 1, lines > 1 ? left + labelColumns[level] : left + firstDataColumn - 1));
        if (firstHeaderRow > 0)
            Merge(Columns, _ => true, (line, level, lines) =>
                new RangeRef(top + firstHeaderRow + level, left + firstDataColumn + line, lines > 1 ? top + firstHeaderRow + level : top + firstDataRow - 1, left + firstDataColumn + line + lines - 1));
        return merges;

        void Merge(Axis axis, Func<int, bool> merged, Func<int, int, int, RangeRef> range)
        {
            var last = axis.Fields.Count - 1;
            for (var i = 0; i < axis.Lines.Count; i++)
            {
                var line = axis.Lines[i];
                if (line.Type == "blank" || last < 1)
                    continue;
                var own = line.Type == "grand" ? 0 : line.Path.Count - 1;
                for (var level = line.Type == "data" ? line.Repeat : own; level <= own && level < last; level++)
                {
                    if (!merged(level))
                        continue;
                    var end = i;
                    // The label of the line's own item stands for all that is inside it, those outside it go on below.
                    if (level < own)
                    {
                        while (end + 1 < axis.Lines.Count && axis.Lines[end + 1].Type != "blank" && axis.Lines[end + 1].Repeat > level)
                            end++;
                        if (end == i)
                            continue;
                    }
                    var place = range(i, level, end - i + 1);
                    if (place.Count > 1)
                        merges.Add(place);
                }
            }
        }
    }
}
