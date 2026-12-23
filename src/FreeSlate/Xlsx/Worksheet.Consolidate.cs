using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx;

/// <summary>
/// How cells were last consolidated onto a sheet: what Excel's command (Data, Consolidate) offers the next time. Kept in the file.
/// </summary>
/// <param name="Function">What was made of the values.</param>
/// <param name="TopLabels">Whether columns were matched by the labels in the sources' first rows.</param>
/// <param name="LeftLabels">Whether rows were matched by the labels in the sources' first columns.</param>
/// <param name="Links">Whether the result was made of formulas that lead to the sources.</param>
/// <param name="Sources">The sources as formulas name them, in the order they were taken: 'Q1'!A1:D4, a name.</param>
public sealed record Consolidation(PivotFunction Function, bool TopLabels, bool LeftLabels, bool Links, IReadOnlyList<string> Sources);

// Putting ranges of several sheets together in one (Data, Consolidate).
public sealed partial class Worksheet
{
    /// <summary>How cells were last consolidated onto this sheet; null where they never were.</summary>
    public Consolidation? Consolidation => Consolidator.Kept(this);

    /// <summary>
    /// Puts ranges of cells together in one, as Excel's command does (Data, Consolidate; measured:
    /// tests/corpus/xlsx/questions/make/31-consolidate): cells at the same place, or below and beside the same labels,
    /// become one value by a function. The sources are taken by the names of their sheets, then from the top and the
    /// left, those of other workbooks first, whatever order they are given in. Labels are the same whatever the case of
    /// their letters; one new to the result goes before the next label of its source that is there already, else to the
    /// end; blank ones are left out, and what stands twice under one label is added in twice. One cell as the
    /// destination takes all that comes; several rows or columns take no more than they hold, a single row or column
    /// any number downwards or to the right. Labels that stand in the first column or row of such a destination stay,
    /// and only what belongs to them is taken: * and ? in them stand for other characters. Numbers alone count, all that
    /// is filled for <see cref="PivotFunction.Count"/>; a cell with none is emptied, and an error stays one. Each result
    /// takes the number format of the first number it is made of; other formats stay. What was asked is kept with the
    /// sheet (<see cref="Consolidation"/>).
    /// </summary>
    /// <param name="destination">Where the result goes: its first cell, or the cells it may fill.</param>
    /// <param name="sources">The ranges, of this workbook's sheets or of another open one's; whole columns end where the sheet does.</param>
    /// <param name="function">What is made of the values.</param>
    /// <param name="topLabels">Whether the first row of every source holds labels to match the columns by.</param>
    /// <param name="leftLabels">Whether the first column of every source holds labels to match the rows by.</param>
    /// <param name="links">
    /// Whether the results are formulas over cells that lead to the sources: for each row of a source one is put in
    /// above the result's, folded away one step deep in the outline, and with labels at the left a column that names
    /// the source's workbook. Another workbook needs a file for them to lead to (<see cref="Workbook.FileName"/>).
    /// </param>
    /// <returns>The cells the result takes, its labels and the rows and columns put in among them.</returns>
    /// <exception cref="InvalidOperationException">What Excel refuses: a source that overlaps the destination, links to the same sheet, locked cells of a protected sheet.</exception>
    public RangeRef Consolidate(RangeRef destination, IReadOnlyList<SheetRange> sources, PivotFunction function = PivotFunction.Sum, bool topLabels = false, bool leftLabels = false, bool links = false)
    {
        ArgumentNullException.ThrowIfNull(sources);
        return Consolidator.Run(this, Checked(destination), [.. sources.Select(s => new Consolidator.Source(s.Sheet, s.Range))], function, topLabels, leftLabels, links);
    }

    /// <summary>
    /// Puts ranges of cells together in one: the sources named as formulas do ("Q1!A1:D4"), a sheet of its own among
    /// them where its name stands before it, or by a defined name.
    /// </summary>
    /// <inheritdoc cref="Consolidate(RangeRef, IReadOnlyList{SheetRange}, PivotFunction, bool, bool, bool)"/>
    /// <exception cref="ArgumentException">A source that names no cells of one sheet.</exception>
    public RangeRef Consolidate(string destination, IReadOnlyList<string> sources, PivotFunction function = PivotFunction.Sum, bool topLabels = false, bool leftLabels = false, bool links = false)
    {
        ArgumentNullException.ThrowIfNull(sources);
        return Consolidator.Run(this, Checked(RangeRef.Parse(destination)), [.. sources.Select(s => Consolidator.Named(this, s))], function, topLabels, leftLabels, links);
    }
}
