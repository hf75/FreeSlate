using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What lies on the cells of sheets as macros ask for it again and again: read once and kept until the workbook changes.
public sealed partial class ExcelApplication
{
    /// <summary>Something read of a sheet.</summary>
    sealed class SheetReading<T>(Func<Worksheet, T> read)
    {
        (WeakReference<Worksheet> Sheet, (int, int, int, int, int) At, T Value)? known;

        public T Of(Worksheet sheet)
        {
            var at = sheet.Workbook.Stamp;
            if (known is { } last && last.At == at && last.Sheet.TryGetTarget(out var same) && same == sheet)
                return last.Value;
            var value = read(sheet);
            // Reading may load the sheet, which counts on.
            known = (new WeakReference<Worksheet>(sheet), sheet.Workbook.Stamp, value);
            return value;
        }
    }

    readonly SheetReading<IReadOnlyList<CellNote>> notes = new(sheet => sheet.Notes);
    readonly SheetReading<IReadOnlyList<CommentThread>> threads = new(sheet => sheet.Comments);
    readonly SheetReading<IReadOnlyList<Hyperlink>> links = new(sheet => sheet.Hyperlinks);
    readonly SheetReading<IReadOnlyList<SheetValidation>> validations = new(sheet => sheet.Validations);
    readonly SheetReading<IReadOnlyList<int>> rowBreaks = new(sheet => PageBreaks.All(sheet, true)), columnBreaks = new(sheet => PageBreaks.All(sheet, false));
    readonly ConditionalWeakTable<Worksheet, SheetRules> rules = new();
    readonly ConditionalWeakTable<Worksheet, SheetSparks> sparks = new();

    /// <summary>The notes of a sheet.</summary>
    internal IReadOnlyList<CellNote> NotesOf(Worksheet sheet) => notes.Of(sheet);

    /// <summary>The threads of comments of a sheet.</summary>
    internal IReadOnlyList<CommentThread> ThreadsOf(Worksheet sheet) => threads.Of(sheet);

    /// <summary>The links of a sheet's cells.</summary>
    internal IReadOnlyList<Hyperlink> LinksOf(Worksheet sheet) => links.Of(sheet);

    /// <summary>The rules for what the cells of a sheet may be given.</summary>
    internal IReadOnlyList<SheetValidation> ValidationsOf(Worksheet sheet) => validations.Of(sheet);

    /// <summary>The rows, or the columns, of a sheet that begin a page.</summary>
    internal IReadOnlyList<int> BreaksOf(Worksheet sheet, bool rows) => (rows ? rowBreaks : columnBreaks).Of(sheet);

    /// <summary>The rules of the conditional formats of a sheet, as macros hold them.</summary>
    internal SheetRules RulesOf(Worksheet sheet) => rules.GetValue(sheet, s => new SheetRules(s));

    /// <summary>The groups of sparklines of a sheet, as macros hold them.</summary>
    internal SheetSparks SparksOf(Worksheet sheet) => sparks.GetValue(sheet, s => new SheetSparks(s));
}
