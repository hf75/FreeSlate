using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Sheets as macros add, copy, move, show and select them, one or several at once, each with its events in Excel's order; and what the application knows of a sheet that no file says.
public sealed partial class ExcelApplication
{
    // ---- Adding

    /// <summary>
    /// Sheets.Add, and Add of the collections of one kind: new sheets before the one in front, or where Before or After says. Each comes to the front by itself, with its events (measured).
    /// </summary>
    /// <param name="book">The workbook.</param>
    /// <param name="a">Before, After, Count, and Type where <paramref name="kind"/> is null.</param>
    /// <param name="kind">The kind of the collection; null for one of any kind.</param>
    /// <returns>The sheet made last.</returns>
    internal async ValueTask<Worksheet> AddSheetsAsync(Workbook book, VbaArguments a, SheetKind? kind, bool international = false)
    {
        var (before, after) = PlaceOf(a, 0, "Add", "Sheets");
        if ((before ?? after) is { } beside && beside.Workbook != book)
            throw ExcelErrors.MethodFailed("Add", "Sheets");
        var count = a.Whole(2, 1);
        if (count is < 1 or > 255)
            throw ExcelErrors.MethodFailed("Add", "Sheets");
        var made = kind ?? SheetKind.Worksheet;
        if (a.Count > 3 && a.Has(3) && !a[3].IsText)
        {
            made = a[3].ToInt32() switch
            {
                -4167 => SheetKind.Worksheet,
                -4109 => SheetKind.Chart,
                3 or 4 => SheetKind.Macro,
                -4116 => SheetKind.Dialog,
                _ => throw ExcelErrors.MethodFailed("Add", "Sheets"),
            };
            international = a[3].ToInt32() == 4;
        }
        else if (a.Count > 3 && a.Has(3))
            throw ExcelErrors.NotDone("Sheets.Add makes no sheets from a template");
        Worksheet? last = null;
        for (var i = 0; i < count; i++)
        {
            var front = book.ActiveSheet;
            // Each goes to the place that was said, before those made already: the last stands first (measured).
            last = Make(book, made, after != null ? null : last ?? before ?? front, after, international);
            book.SelectSheets([last], last);
            if (made == SheetKind.Chart)
                await RaiseAsync(book, "NewChart", "WorkbookNewChart", ObjectOf(last));
            await AddedAsync(last, front);
        }
        return last!;
    }

    static Worksheet Make(Workbook book, SheetKind kind, Worksheet? before, Worksheet? after, bool international = false)
    {
        if (kind == SheetKind.Worksheet)
            return book.AddSheet(before, after);
        if (kind == SheetKind.Macro)
            return book.AddMacroSheet(before, after, international);
        if (kind == SheetKind.Dialog)
            return book.AddDialogSheet(before, after);
        Worksheet? made = null;
        MakeChartSheet(book, before, after, kind == SheetKind.Chart, ref made);
        return made ?? throw ExcelErrors.NotDone($"Sheets.Add makes no sheet of the kind {kind}");
    }

    /// <summary>Adds a chart sheet, by whoever describes charts.</summary>
    static partial void MakeChartSheet(Workbook book, Worksheet? before, Worksheet? after, bool isChart, ref Worksheet? made);

    /// <summary>The sheet Before or After names, of which only one may be given.</summary>
    static (Worksheet? Before, Worksheet? After) PlaceOf(VbaArguments a, int first, string method, string type)
    {
        var before = a.Has(first) ? One(a[first]) : null;
        var after = a.Has(first + 1) ? One(a[first + 1]) : null;
        return before == null || after == null ? (before, after) : throw ExcelErrors.MethodFailed(method, type);

        Worksheet One(VbaValue value) => value.AsObject is SheetPart { IsSheet: true, Sheet: var sheet } ? sheet : throw ExcelErrors.MethodFailed(method, type);
    }

    // ---- Copying and moving

    /// <summary>Copies sheets before or after another, of this workbook or of another that is open; into a new workbook where no place is said. The first of the copies comes to the front.</summary>
    internal async ValueTask CopySheetsAsync(IReadOnlyList<Worksheet> sheets, VbaArguments a, string type)
    {
        var (before, after) = PlaceOf(a, 0, "Copy", type);
        var book = sheets[0].Workbook;
        if ((before ?? after) is not { } beside)
        {
            Settle(book);
            await NewOfAsync(book.CopySheetsToNew(sheets, NameOf(book)), book);
            return;
        }
        var target = beside.Workbook;
        var front = target.ActiveSheet;
        Settle(book);
        var copies = target == book ? book.CopySheets(sheets, before, after) : target.TakeSheets(sheets, before, after, NameOf(book));
        EnableLike(book, target);
        await ArrivedAsync(target, front, copies);
    }

    /// <summary>Of sheets that came into a workbook or moved in it the first comes to the front, and is the only one selected (measured).</summary>
    ValueTask ArrivedAsync(Workbook book, Worksheet front, IReadOnlyList<Worksheet> sheets)
    {
        foreach (var sheet in sheets)
            Join(sheet);
        book.SelectSheets([sheets.FirstOrDefault(s => s.Visibility == SheetVisibility.Visible) ?? front]);
        return ArrivedAsync(book, front);
    }

    /// <summary>Moves sheets before or after another; into a new workbook where no place is said. They come to the front.</summary>
    internal async ValueTask MoveSheetsAsync(IReadOnlyList<Worksheet> sheets, VbaArguments a, string type)
    {
        var (before, after) = PlaceOf(a, 0, "Move", type);
        var book = sheets[0].Workbook;
        var front = book.ActiveSheet;
        if ((before ?? after) is { } beside && beside.Workbook == book)
        {
            // One of those that move cannot be the place: the next that stays is.
            if (before != null)
                before = book.Sheets.Skip(before.Index).FirstOrDefault(s => !sheets.Contains(s));
            else
                after = book.Sheets.Take(after!.Index + 1).LastOrDefault(s => !sheets.Contains(s));
            if ((before, after) is (null, null) && sheets.Count < book.Sheets.Count)
            {
                if (a.Has(0))
                    after = book.Sheets.Last(s => !sheets.Contains(s));
                else
                    before = book.Sheets.First(s => !sheets.Contains(s));
            }
            var last = after;
            foreach (var sheet in sheets.OrderBy(s => s.Index).ToArray())
            {
                if (last != null)
                    book.MoveSheet(sheet, after: last);
                else if (before != null)
                    book.MoveSheet(sheet, before);
                if (last != null)
                    last = sheet;
            }
            await ArrivedAsync(book, front, [.. sheets.OrderBy(s => s.Index)]);
            return;
        }
        Settle(book);
        if ((before ?? after) is not { } there)
        {
            var made = book.MoveSheetsToNew(sheets, NameOf(book), book.Culture.Info.NewBook + (this.made + 1).ToString(CultureInfo.InvariantCulture));
            Pend(book);
            await NewOfAsync(made, book);
            return;
        }
        var target = there.Workbook;
        front = target.ActiveSheet;
        var closes = !book.Sheets.Any(s => s.Visibility == SheetVisibility.Visible && !sheets.Contains(s));
        var moved = target.MoveSheetsHere(sheets, before, after, NameOf(book), NameOf(target));
        EnableLike(book, target);
        if (closes)
        {
            // A workbook whose last sheet went is not there any more, and nobody hears of that (measured).
            Close(book);
            active = null;
            await ArrivedAsync(target, front, moved);
            return;
        }
        Pend(book);
        await ArrivedAsync(target, front, moved);
    }

    /// <summary>Sheets were copied or moved: another may be in front, of another workbook, and the formulas are calculated; the events come in this order (measured).</summary>
    async ValueTask ArrivedAsync(Workbook book, Worksheet front)
    {
        Pend(book);
        if (book != active)
            await ActivateAsync(book);
        if (book.ActiveSheet != front)
            await FrontAsync(front, book.ActiveSheet);
        await CalculatedAsync(book);
    }

    /// <summary>What code sheets brought along runs where that of their workbook did.</summary>
    void EnableLike(Workbook from, Workbook to)
    {
        if (AllowsMacros(from) && to.Macros != null && Find(to).Machine == null)
            EnableMacros(to);
    }

    /// <summary>A workbook that was made of sheets of another is a new one; its sheet hears that it is in front (measured).</summary>
    async ValueTask NewOfAsync(Workbook book, Workbook from)
    {
        book.Clock = () => Host.Now;
        var before = active;
        TakeIn(book, book.Macros != null ? 52 : 51);
        EnableLike(from, book);
        // It was never saved.
        book.Saved = false;
        active = before;
        await RaiseAsync(Object, "NewWorkbook", new WorkbookObject(book));
        await ActivateAsync(book);
        await RaiseAsync(book.ActiveSheet, "Activate", "SheetActivate");
        await CalculatedAsync(book);
    }

    // ---- Deleting and hiding

    /// <summary>Deletes sheets as Delete does it: the user is asked once where one of them holds something, unless DisplayAlerts is off.</summary>
    /// <returns>False where the user kept them.</returns>
    internal async ValueTask<bool> DeleteSheetsAsync(IReadOnlyList<Worksheet> sheets)
    {
        var book = sheets[0].Workbook;
        if (book.Sheets.Count(s => s.Visibility == SheetVisibility.Visible && !sheets.Contains(s)) == 0)
            throw ExcelErrors.MethodFailed("Delete", sheets.Count == 1 ? "Worksheet" : "Sheets");
        if (sheets.Any(s => !s.HasCells || s.UsedRange != null)
            && !await ConfirmAsync("Microsoft Excel will permanently delete what you selected. Do you want to continue?", 1 + 48, VbaMessageButton.Ok))
            return false;
        await DeleteAsync(sheets);
        return true;
    }

    /// <summary>Something Excel asks itself before it does it; with DisplayAlerts off it takes the answer that Enter means.</summary>
    /// <param name="text">The question.</param>
    /// <param name="style">The buttons, by the numbers of MsgBox.</param>
    /// <param name="wanted">The answer by which it is done.</param>
    internal async ValueTask<bool> ConfirmAsync(string text, int style, VbaMessageButton wanted) => !DisplayAlerts || await Host.Confirm(new VbaMessage(text, style, "Microsoft Excel")) == wanted;

    /// <summary>Shows or hides a sheet. The one in front leaves its place to the next that shows, or to the one before, with the events of that.</summary>
    internal async ValueTask ShowSheetAsync(Worksheet sheet, SheetVisibility visibility)
    {
        if (sheet.Visibility == visibility)
            return;
        var front = sheet.Workbook.ActiveSheet;
        sheet.Visibility = visibility;
        if (sheet.Workbook.ActiveSheet != front)
            await FrontAsync(front, sheet.Workbook.ActiveSheet);
    }

    // ---- Selecting

    /// <summary>
    /// Select of sheets: their tabs are selected, the first of them comes to the front. With Replace False they are selected along with those that are already.
    /// </summary>
    /// <exception cref="VbaException">Error 1004: one is hidden, or the workbook is not in front (both measured).</exception>
    internal async ValueTask SelectSheetsAsync(IReadOnlyList<Worksheet> sheets, bool replaces)
    {
        var book = sheets.Count > 0 ? sheets[0].Workbook : throw ExcelErrors.MethodFailed("Select", "Sheets");
        if (book != active || sheets.Any(s => s.Visibility != SheetVisibility.Visible))
            throw ExcelErrors.MethodFailed("Select", sheets.Count == 1 ? "Worksheet" : "Sheets");
        var front = book.ActiveSheet;
        // The first an array names comes to the front, also where another of them is there (measured: Sheets(Array("Third", "First")).Select shows Third).
        var target = replaces ? sheets[0] : front;
        book.SelectSheets(replaces ? sheets : [.. book.SelectedSheets.Union(sheets)], target);
        if (target != front)
            await FrontAsync(front, target);
    }

    // ---- What no file says of a sheet

    /// <summary>What the application keeps of a sheet as long as it is open.</summary>
    sealed class SheetState
    {
        /// <summary>The cells the user may scroll to and select; null for all.</summary>
        public RangeRef? ScrollArea;

        /// <summary>What may be selected on the sheet while it is protected (XlEnableSelection): 0 all, 1 the cells that are not locked, -4142 none.</summary>
        public int EnabledSelection;
    }

    readonly System.Runtime.CompilerServices.ConditionalWeakTable<Worksheet, SheetState> states = [];

    SheetState StateOf(Worksheet sheet) => states.GetOrCreateValue(sheet);

    internal RangeRef? ScrollAreaOf(Worksheet sheet) => states.TryGetValue(sheet, out var state) ? state.ScrollArea : null;

    internal void SetScrollArea(Worksheet sheet, RangeRef? area) => StateOf(sheet).ScrollArea = area;

    internal int EnabledSelection(Worksheet sheet) => states.TryGetValue(sheet, out var state) ? state.EnabledSelection : 0;

    internal void SetEnabledSelection(Worksheet sheet, int choice) => StateOf(sheet).EnabledSelection = choice is 0 or 1 or -4142 ? choice : throw ExcelErrors.CannotSet("EnableSelection", "Worksheet");

    /// <summary>Whether the protection of a sheet holds back users only, and macros change it as they like (UserInterfaceOnly).</summary>
    internal bool IsForUsersOnly(Worksheet sheet) => sheet.ProtectsUsersOnly;

    internal void SetForUsersOnly(Worksheet sheet, bool value) => sheet.ProtectsUsersOnly = value;

    /// <summary>
    /// Refuses a change of cells a protected sheet keeps, for macros as for users, with error 1004; every member that sets values or formulas calls it first. (Commands of the engine that move or format cells refuse by themselves.)
    /// </summary>
    internal void CheckEditable(Worksheet sheet, IReadOnlyList<RangeRef> ranges)
    {
        if (!sheet.IsProtected || sheet.ProtectsUsersOnly)
            return;
        foreach (var range in ranges)
        {
            if (!sheet.CanEdit(range))
                throw ExcelErrors.Failed(Editing.Refusals.Protected);
        }
    }

    /// <summary>
    /// Refuses what a protection keeps from macros even where it is meant for users only (UserInterfaceOnly): rules, validations, notes, sorting, links taken away (measured). What the protection
    /// allows users it allows macros.
    /// </summary>
    internal static void CheckFreed(Worksheet sheet, SheetAllowances allowance = SheetAllowances.None)
    {
        if (sheet.ProtectsUsersOnly && sheet.IsProtected && (allowance == SheetAllowances.None || !sheet.Allowances.HasFlag(allowance)))
            throw ExcelErrors.Failed(Editing.Refusals.Protected);
    }

    // ---- Calculation of one sheet

    /// <summary>Worksheet.Calculate: no event (measured).</summary>
    internal void CalculateSheet(Worksheet sheet)
    {
        if (CalculatesItself)
            Settle(sheet.Workbook);
        else
            sheet.Workbook.Recalculate();
    }

    /// <summary>The first cell of a sheet that needs its own result, once the workbook is calculated; null where there is none or the workbook lets formulas go round (Iterate).</summary>
    internal CellRef? CircularCell(Worksheet sheet)
    {
        Settle(sheet.Workbook);
        return sheet.Circle(entered is { } last && last.Sheet.Workbook == sheet.Workbook && last.Sheet.Index >= 0 ? last : null);
    }

    /// <summary>The cells that were given something last.</summary>
    (Worksheet Sheet, CellRef Cell)? entered;

    // ---- Several sheets at once

    /// <summary>FillAcrossSheets: what cells of one of the sheets hold goes to the same cells of the others.</summary>
    /// <param name="sheets">The sheets.</param>
    /// <param name="source">Cells of one of them.</param>
    /// <param name="kind">XlFillWith: -4104 all, 2 the contents, -4122 the formats.</param>
    internal async ValueTask FillAcrossAsync(IReadOnlyList<Worksheet> sheets, RangeObject source, int kind)
    {
        if (!sheets.Contains(source.Sheet) || source.Areas.Count > 1 || kind is not (-4104 or 2 or -4122))
            throw ExcelErrors.MethodFailed("FillAcrossSheets", "Sheets");
        var options = new PasteOptions { Kind = kind switch { 2 => PasteKind.Formulas, -4122 => PasteKind.Formats, _ => PasteKind.All } };
        foreach (var sheet in sheets.Where(s => s != source.Sheet && s.HasCells))
        {
            source.Sheet.CopyCells(source.Area, sheet, source.Area, options);
            await Altered(sheet, source.Area);
        }
    }
}
