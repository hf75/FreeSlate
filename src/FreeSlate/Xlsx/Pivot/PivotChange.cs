using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A change of pivot tables that is made whole or not at all: their definitions and their cache are changed, then the
/// tables are laid out; where anything is refused on the way, all is as it was before.
/// </summary>
static class PivotChange
{
    /// <param name="book">The workbook.</param>
    /// <param name="tables">The tables that change and are laid out, unless they wait for it (<see cref="PivotTable.ManualUpdate"/>).</param>
    /// <param name="cache">Their cache, where it changes too.</param>
    /// <param name="change">The change of the definitions.</param>
    public static void Run(Workbook book, IReadOnlyList<PivotTable> tables, PivotCache? cache, Action change)
    {
        foreach (var sheet in tables.Select(t => t.Sheet).Distinct())
        {
            RangeEditor.Ready(sheet);
            if (Refusals.Protection(sheet) is { } protection && (string?)protection.Attribute("pivotTables") is not ("0" or "false"))
                throw new InvalidOperationException(Refusals.Protected);
        }
        if (tables.Any(t => t.Answers is KeptAnswers))
            throw new InvalidOperationException("The PivotTable report takes its values from the data model.");
        var kept = tables.Select(t => (Table: t, Bytes: t.Keep(), Before: t.Filled)).ToList();
        var definition = cache?.Keep();
        try
        {
            change();
            foreach (var (table, _, _) in kept)
            {
                table.Modernize();
                table.Write();
            }
            PivotLayout.Apply([.. kept.Where(k => !k.Table.ManualUpdate).Select(k => (k.Table, (List<RangeRef>?)k.Before))]);
            foreach (var (table, _, _) in kept.Where(k => !k.Table.OnSheet))
                SheetlessCharts.Follow(table);
        }
        catch
        {
            foreach (var (table, bytes, _) in kept)
                table.Restore(bytes);
            if (definition is { } was)
                cache!.Restore(was);
            throw;
        }
        book.Edited();
    }
}
