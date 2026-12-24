using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Which sheets of a workbook a collection has.</summary>
enum SheetGroup
{
    All, Worksheets, Charts, Macros, InternationalMacros, Dialogs, Modules,
}

/// <summary>Sheets of a workbook: all of them, those of a kind, or some that were chosen by an array of names.</summary>
sealed partial class SheetsObject(Workbook book, SheetGroup group, IReadOnlyList<Worksheet>? chosen = null) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SheetsObject>("Sheets", t =>
    {
        t.Collection("Object", o => o.Count, (o, index) => o.Item(index));
        t.Method("Add([Before], [After], [Count], [Type]) As Object", async (o, a) => await o.AddAsync(a));
        t.Method("Add2([Before], [After], [Count], [NewLayout]) As Object", async (o, a) => await o.AddAsync(a));
        t.Method("Copy([Before], [After])", async (o, a) => await o.Excel.CopySheetsAsync(o.Some, a, "Sheets"));
        t.Method("Move([Before], [After])", async (o, a) => await o.Excel.MoveSheetsAsync(o.Some, a, "Sheets"));
        t.Method("Delete", async (o, _) => { await o.Excel.DeleteSheetsAsync(o.Some); });
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectSheetsAsync(o.Some, a.Flag(0, true)));
        t.Method("FillAcrossSheets(Range As Range, [Type As XlFillWith = -4104])", async (o, a) => await o.Excel.FillAcrossAsync(o.Some, a.Range(0), a.Whole(1, -4104)));
        // Of all sheets at once it cannot be read, nor said that they show (measured); several that an array names can be hidden.
        t.Get("Visible", _ => throw ExcelErrors.CannotGet("Visible", "Sheets"));
        t.Let("Visible", async (o, _, value) => await o.HideAsync(value));
        t.Method($"PrintOut({WindowObject.PrintParameters}, [IgnorePrintAreas])", async (o, a) => { await o.Excel.PrintAsync(o.Some, a); });
        t.Method($"_PrintOut({WindowObject.PrintParameters})", async (o, a) => { await o.Excel.PrintAsync(o.Some, a); });
        t.Method("__PrintOut([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate])", async (o, a) => { await o.Excel.PrintAsync(o.Some, a); });
        t.Method("PrintPreview([EnableChanges])", async (o, _) => { await o.Excel.PreviewAsync(o.Some); });
        AddCells(t);
        t.Inherits(Shared);
    });

    /// <summary>The breaks of pages of the sheets.</summary>
    static partial void AddCells(VbaTypeBuilder<SheetsObject> t);

    /// <summary>The number of a sheet's kind (XlSheetType).</summary>
    public static int TypeOf(Worksheet sheet) => sheet.Kind switch { SheetKind.Chart => -4109, SheetKind.Macro => sheet.Workbook.IsInternational(sheet) ? 4 : 3, SheetKind.Dialog => -4116, _ => -4167 };

    public override VbaType Type => Described;

    /// <summary>The sheets in the order of their tabs, or in that of the array that chose them.</summary>
    public IReadOnlyList<Worksheet> Members => chosen ?? group switch
    {
        SheetGroup.All => Book.Sheets,
        SheetGroup.Worksheets => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Worksheet)],
        SheetGroup.Charts => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Chart)],
        SheetGroup.Macros => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Macro)],
        // The other collection has those of both kinds (measured).
        SheetGroup.InternationalMacros => [.. Book.Sheets.Where(Book.IsInternational)],
        SheetGroup.Dialogs => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Dialog)],
        _ => [],
    };

    /// <summary>How many it has; modules are no sheets of the engine.</summary>
    int Count => group == SheetGroup.Modules ? Excel.ModulesOf(Book).Count : Members.Count;

    /// <summary>The sheets a command is for, of which there has to be one.</summary>
    IReadOnlyList<Worksheet> Some => Members is { Count: > 0 } some ? some : throw ExcelErrors.Failed();

    VbaObject Item(VbaValue index)
    {
        if (group == SheetGroup.Modules)
        {
            var modules = Excel.ModulesOf(Book);
            return ArgumentReading.Place(index, modules.Count, i => modules[i].Name) is >= 0 and var at ? new ModuleObject(Book, modules[at]) : throw ExcelErrors.OutOfRange();
        }
        var members = Members;
        if (index.AsArray is not { } many)
            return Excel.ObjectOf(One(index));
        var some = new List<Worksheet>();
        for (var i = 0; i < many.Length; i++)
            some.Add(One(many.ElementAt(i)));
        return new SheetsObject(Book, group, some);

        Worksheet One(VbaValue index) => ArgumentReading.Place(index, members.Count, i => members[i].Name) is >= 0 and var place ? members[place] : throw ExcelErrors.OutOfRange();
    }

    async ValueTask<VbaValue> AddAsync(VbaArguments a) => group == SheetGroup.Modules ? ModuleObject.Add(Book, a.Whole(2, 1)) : Excel.ObjectOf(await Excel.AddSheetsAsync(Book, a, group switch
    {
        SheetGroup.All or SheetGroup.Worksheets => null,
        SheetGroup.Charts => SheetKind.Chart,
        SheetGroup.Macros or SheetGroup.InternationalMacros => SheetKind.Macro,
        SheetGroup.Dialogs => SheetKind.Dialog,
        _ => null,
    }, group == SheetGroup.InternationalMacros));

    async ValueTask HideAsync(VbaValue value)
    {
        var number = value.ToInt32();
        if (chosen == null || number is not (0 or 2))
            throw ExcelErrors.CannotSet("Visible", "Sheets");
        foreach (var sheet in Some)
            await Excel.ShowSheetAsync(sheet, number == 0 ? SheetVisibility.Hidden : SheetVisibility.VeryHidden);
    }
}
