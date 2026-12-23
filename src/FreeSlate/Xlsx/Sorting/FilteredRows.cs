namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// The rows the filters of a sheet hide. What changes several cells at once leaves the ones in them as they are: values, formulas, formats given to a range,
/// clearing, copying, deleting (measured). Rows hidden by hand take part like any others.
/// </summary>
static class FilteredRows
{
    /// <summary>Areas without the rows filters hide: each split where such rows lie, nothing of it where all are hidden. The areas themselves where there are none.</summary>
    public static IReadOnlyList<RangeRef> Left(Worksheet sheet, IReadOnlyList<RangeRef> areas)
    {
        if (!areas.Any(a => Hides(sheet, a.Row, a.LastRow)) || Ranges(sheet) is not { Count: > 0 } filtered)
            return areas;
        var left = new List<RangeRef>();
        foreach (var area in areas)
        {
            var from = area.Row;
            var last = Math.Min(area.LastRow, sheet.Cells.RowCount - 1);
            for (var r = area.Row; r <= last; r++)
            {
                if (!sheet.RowHidden(r) || !filtered.Exists(f => r > f.Row && r <= f.LastRow))
                    continue;
                if (r > from)
                    left.Add(area with { Row = from, LastRow = r - 1 });
                from = r + 1;
            }
            if (from <= area.LastRow)
                left.Add(area with { Row = from });
        }
        return left;
    }

    /// <summary>Whether a filter hides a row.</summary>
    public static bool Hides(Worksheet sheet, int row) => sheet.RowHidden(row) && Ranges(sheet).Exists(f => row > f.Row && row <= f.LastRow);

    static bool Hides(Worksheet sheet, int first, int last)
    {
        last = Math.Min(last, sheet.Cells.RowCount - 1);
        for (var r = first; r <= last; r++)
        {
            if (sheet.RowHidden(r))
                return true;
        }
        return false;
    }

    /// <summary>The ranges, headers and all, whose filters hide rows: the sheet's own, its tables', the list an advanced filter went over.</summary>
    static List<RangeRef> Ranges(Worksheet sheet)
    {
        var ranges = new List<RangeRef>();
        Filtering.Buttons(sheet, ranges);
        if (Filtering.Range(sheet) == null && Filtering.Filtered(sheet) && Filtering.Database(sheet) is { } list)
            ranges.Add(list);
        return ranges;
    }
}
