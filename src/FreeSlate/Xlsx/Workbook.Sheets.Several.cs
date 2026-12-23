using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

// Several sheets copied at once, as Excel does it for tabs that are selected together.
public sealed partial class Workbook
{
    /// <summary>
    /// Copies sheets before or after another (to the end where neither is given), one behind the other in the order of their tabs. A copy refers to the copies of the others, not to the sheets
    /// themselves, which is what makes it another thing than copying one after the other (measured: Second and Third, which holds =Second!A1+A1, give 'Third (2)' with ='Second (2)'!A1+A1).
    /// </summary>
    /// <returns>The copies in the order of the tabs.</returns>
    public IReadOnlyList<Worksheet> CopySheets(IReadOnlyList<Worksheet> originals, Worksheet? before = null, Worksheet? after = null)
    {
        ArgumentNullException.ThrowIfNull(originals);
        var ordered = originals.Distinct().OrderBy(s => sheets.IndexOf(s)).ToArray();
        foreach (var sheet in ordered)
            Check(sheet);
        CheckStructure();
        var copies = new Dictionary<Worksheet, Worksheet>();
        Worksheet? last = null;
        foreach (var sheet in ordered)
            copies[sheet] = last = last == null ? CopySheet(sheet, before, after) : CopySheet(sheet, after: last);
        if (copies.Count > 1)
        {
            var rewriter = new SheetsReplaced(this, copies);
            SheetEdits.Sheets(this, copies.Values, rewriter);
            SheetEdits.Names(this, Names.Where(n => n.Sheet is { } own && copies.ContainsValue(own)), rewriter);
            foreach (var copy in copies.Values.Where(c => c.Part != null))
            {
                var parts = SheetParts.Reachable(Package, copy.Part!, null).ToList();
                SheetEdits.Charts(this, rewriter, parts.Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase)));
                ExtendedNames.Copy(this, parts, r => FormulaParser.TryParse(r, 0, 0) is { } parsed && rewriter.Name(parsed) is { } made ? FormulaWriter.Write(made, 0, 0) : null);
            }
            ExtendedNames.Sweep(this);
            // What controls, texts of cells and pictures of cells name, too (measured: the box of Two linked to One!$C$1 is linked to 'One (2)'!$C$1 in Two (2)).
            ObjectEdits.Formulas(copies.Values, (parsed, _) => rewriter.Name(parsed));
            Edited();
        }
        return [.. copies.Values];
    }

    /// <summary>Copies sheets into a workbook of their own.</summary>
    public Workbook CopySheetsToNew(IReadOnlyList<Worksheet> originals) => throw new NotSupportedException("Sheets are not copied to other workbooks yet.");

    /// <summary>Copies sheets of another workbook into this one.</summary>
    public IReadOnlyList<Worksheet> TakeSheets(IReadOnlyList<Worksheet> originals, Worksheet? before = null, Worksheet? after = null) => throw new NotSupportedException("Sheets are not copied to other workbooks yet.");
}
