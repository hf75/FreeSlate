using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

/// <summary>How names are put into formulas (the options of Excel's Apply Names).</summary>
public sealed record NameUse
{
    /// <summary>Whether a name stands for its cells however a formula names them; if not, only for absolute references ($B$2).</summary>
    public bool IgnoreRelativeAbsolute { get; init; } = true;

    /// <summary>Whether a cell that has no name of its own is named by the row and the column it lies in: "North Jan" is what both have in common.</summary>
    public bool UseRowAndColumnNames { get; init; } = true;

    /// <summary>Whether the name of the column is left out for a cell in the formula's own column.</summary>
    public bool OmitColumn { get; init; } = true;

    /// <summary>Whether the name of the row is left out for a cell in the formula's own row.</summary>
    public bool OmitRow { get; init; } = true;

    /// <summary>Whether the name of the column goes before that of the row.</summary>
    public bool ColumnFirst { get; init; }
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Puts names into the formulas of a range for the cells they stand for: =F1*2 becomes =Price*2, =C3 in a table whose rows and columns have names =South Feb (Apply Names). A range
    /// of one cell means the whole sheet, as in Excel. Only names of one range of this sheet with absolute references count, and references without a sheet before them.
    /// </summary>
    /// <param name="range">The cells whose formulas are changed.</param>
    /// <param name="names">The names to put in, the last one first where several stand for the same cells; null for all names that are not hidden. Those the sheet does not know are left out.</param>
    /// <param name="use">The options; null for those Excel begins with.</param>
    /// <returns>False where there was no reference to replace.</returns>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    /// <remarks>
    /// Where the name of the formula's own column or row is left out, Excel enters the formula anew as one of today's: =C3*2 in C9 becomes =South*2, which gives a value for every cell of South and
    /// spills. Set <see cref="NameUse.OmitColumn"/> and <see cref="NameUse.OmitRow"/> to false to have every formula keep its result.
    /// </remarks>
    public bool ApplyNames(RangeRef range, IEnumerable<string>? names = null, NameUse? use = null) => ApplyNames([range], names, use, out _);

    /// <summary>Puts names into the formulas of some cells ("B2:D9").</summary>
    public bool ApplyNames(string ranges, IEnumerable<string>? names = null, NameUse? use = null) => ApplyNames(Ranges(ranges), names, use, out _);

    /// <param name="known">Whether the sheet knows any of the names.</param>
    internal bool ApplyNames(IReadOnlyList<RangeRef> ranges, IEnumerable<string>? names, NameUse? use, out bool known)
    {
        foreach (var range in ranges)
            Checked(range);
        Load();
        var book = Workbook;
        var defined = (names ?? book.Names.Where(n => !n.Hidden && !n.IsBuiltIn).Select(n => n.Name).Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(n => n, StringComparer.OrdinalIgnoreCase))
            .Select(n => book.Names.Find(n, this)).OfType<DefinedName>().ToList();
        known = defined.Count > 0;
        defined.RemoveAll(n => n.Hidden);
        if (Refusals.Protection(this) != null)
            throw new InvalidOperationException(Refusals.Protected);
        if (!known || Cells.Bounds() is not { } used)
            return false;
        var areas = ranges is [{ IsSingleCell: true }] ? [used] : ranges;
        var applier = new NameApplier(this, defined, use ?? new NameUse());
        var changed = new List<(int Row, int Column, ParsedFormula Formula, string? Entered)>();
        var seen = areas.Count > 1 ? new HashSet<CellRef>() : null;
        foreach (var area in areas)
        {
            if (area.Intersect(used) is not { } filled)
                continue;
            for (var r = filled.Row; r <= filled.LastRow; r++)
            {
                if (Cells.Row(r) is not { } line)
                    continue;
                for (var i = 0; i < line.Count; i++)
                {
                    ref readonly var cell = ref line.Cells[i];
                    var c = (int)cell.Column;
                    if (c < filled.Column || c > filled.LastColumn || cell.Formula is not { } formula || seen?.Add(new CellRef(r, c)) == false || FormulaText.Parts(formula) is not { } parts)
                        continue;
                    if (applier.Apply(parts, r, c, Arrays.TryGetValue(Grid.Key(r, c), out _), out var entered) is { } made)
                        changed.Add((r, c, made, entered));
                }
            }
        }
        if (changed.Count == 0)
            return false;
        foreach (var (r, c, made, entered) in changed)
        {
            if (entered != null)
                SetFormulaLocal(r, c, "=" + entered, ReferenceStyle.A1, Culture.EnUS);
            else
                Cells.Ensure(r, c).SetFormula(new Formula(FormulaWriter.Write(made, r, c), r, c) { Parsed = made });
        }
        RangeEditor.Done(book, [this]);
        return true;
    }
}
