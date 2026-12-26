using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A change of pivot tables that is made whole or not at all: their definitions and their cache are changed, then the
/// tables are laid out; where anything is refused on the way, all is as it was before. Tables that share slicers or
/// timelines with them follow (<see cref="SlicerSync"/>), and so do those that share a cache on the data model, which lists
/// the members all of them show.
/// </summary>
static class PivotChange
{
    /// <param name="book">The workbook.</param>
    /// <param name="tables">The tables that change and are laid out, unless they wait for it (<see cref="PivotTable.ManualUpdate"/>).</param>
    /// <param name="cache">Their cache, where it changes too.</param>
    /// <param name="change">The change of the definitions.</param>
    public static void Run(Workbook book, IReadOnlyList<PivotTable> tables, PivotCache? cache, Action change)
    {
        Refusals.Unshared(book);
        var kept = new List<(PivotTable Table, byte[] Bytes, List<RangeRef> Before)>();
        foreach (var sheet in tables.Select(t => t.Sheet).Distinct())
            Ready(sheet);
        var definitions = new List<(PivotCache Cache, Action Restore)>();
        foreach (var table in tables)
            Keep(table);
        if (cache != null)
            KeepCache(cache);
        try
        {
            change();
            SlicerSync.Follow(book, tables, Keep);
            foreach (var (table, _, _) in kept)
            {
                table.Modernize();
                table.Write();
            }
            PivotLayout.Apply([.. kept.Where(k => !k.Table.ManualUpdate).Select(k => (k.Table, (List<RangeRef>?)k.Before))]);
            SlicerSync.Finish(book, [.. kept.Select(k => k.Table)]);
            foreach (var (table, _, _) in kept)
            {
                if (!table.OnSheet)
                    SheetlessCharts.Follow(table);
                else if (!table.ManualUpdate)
                    PivotCharts.Follow(table);
            }
        }
        catch
        {
            foreach (var (table, bytes, _) in kept)
                table.Restore(bytes);
            definitions.ForEach(d => d.Restore());
            throw;
        }
        book.Edited();

        void KeepCache(PivotCache one)
        {
            if (definitions.Exists(d => d.Cache == one))
                return;
            var was = one.Keep();
            definitions.Add((one, () => one.Restore(was)));
        }

        void Keep(PivotTable table)
        {
            if (kept.Exists(k => k.Table == table))
                return;
            Ready(table.Sheet);
            if (table.Answers is KeptAnswers && !table.IsOnModel)
                throw new InvalidOperationException("The PivotTable report takes its values from the data model.");
            kept.Add((table, table.Keep(), table.Filled));
            if (!table.IsOnModel)
                return;
            KeepCache(table.Cache);
            foreach (var other in table.Cache.PivotTables)
                Keep(other);
        }
    }

    /// <summary>Refuses to change what is on a protected sheet.</summary>
    static void Ready(Worksheet sheet)
    {
        RangeEditor.Ready(sheet);
        if (Refusals.Protection(sheet) is { } protection && (string?)protection.Attribute("pivotTables") is not ("0" or "false"))
            throw new InvalidOperationException(Refusals.Protected);
    }
}
