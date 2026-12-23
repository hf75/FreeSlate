using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What is in front: the workbook, its sheet, the cells selected on it. Macros and the program change it by the same methods, which raise the events of it.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Brings a workbook to the front, as the user does by its window: WindowDeactivate and Deactivate of the one that was there, Activate and WindowActivate of this one.
    /// </summary>
    /// <exception cref="InvalidOperationException">The workbook is not open in this application.</exception>
    public async ValueTask ActivateAsync(Workbook book)
    {
        Find(book);
        if (!book.WindowShown)
            book.WindowShown = true;
        if (active == book)
            return;
        var before = active;
        Bring(book);
        SelectedObject = null;
        if (before != null)
            await LeftAsync(before);
        await EnteredAsync(book);
    }

    /// <summary>Brings the next of the windows that show to the front, as Ctrl+F6 does, or the last (Ctrl+Shift+F6).</summary>
    internal async ValueTask ActivateBesideAsync(Workbook book, int step)
    {
        var shown = windows.FindAll(w => w.WindowShown);
        var place = shown.IndexOf(book);
        if (shown.Count < 2 || place < 0)
            return;
        var next = shown[(place + step + shown.Count) % shown.Count];
        if (step > 0 && active == book)
        {
            // The one that was in front goes behind all others.
            windows.Remove(book);
            windows.Add(book);
        }
        await ActivateAsync(next);
    }

    /// <summary>The number of a workbook's window: 1 for the one in front.</summary>
    internal int WindowIndex(Workbook book) => windows.IndexOf(book) + 1;

    /// <summary>Shows or hides the window of a workbook: a hidden one is not in front any more, and one shown comes there.</summary>
    internal async ValueTask ShowWindowAsync(Workbook book, bool shows)
    {
        if (book.WindowShown == shows)
            return;
        book.WindowShown = shows;
        if (shows)
        {
            await ActivateAsync(book);
            return;
        }
        if (active != book)
            return;
        await LeftAsync(book);
        windows.Remove(book);
        windows.Add(book);
        active = windows.Find(w => w.WindowShown);
        SelectedObject = null;
        if (active != null)
            await EnteredAsync(active);
    }

    async ValueTask LeftAsync(Workbook book)
    {
        if (!Listens("Deactivate", "WorkbookDeactivate") && !Listens("WindowDeactivate"))
            return;
        await RaiseAsync(book, "WindowDeactivate", "WindowDeactivate", new WindowObject(book));
        await RaiseAsync(book, "Deactivate", "WorkbookDeactivate");
    }

    async ValueTask EnteredAsync(Workbook book)
    {
        if (!Listens("Activate", "WorkbookActivate") && !Listens("WindowActivate"))
            return;
        await RaiseAsync(book, "Activate", "WorkbookActivate");
        await RaiseAsync(book, "WindowActivate", "WindowActivate", new WindowObject(book));
    }

    /// <summary>
    /// Brings a sheet to the front of its workbook and the workbook to the front, as the user does by the sheet's tab: Deactivate of the one that was there, Activate of this one. Where several sheets
    /// are selected and this is one of them, they stay so.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is hidden, or its workbook is not open in this application.</exception>
    public ValueTask ActivateAsync(Worksheet sheet) => ActivateAsync(sheet, evenHidden: false);

    /// <summary>Activate of a macro, which brings a hidden sheet to the front as well (measured: ActiveSheet is it then, though its tab does not show).</summary>
    internal async ValueTask ActivateAsync(Worksheet sheet, bool evenHidden)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        var book = sheet.Workbook;
        var before = book.ActiveSheet;
        if (before != sheet && evenHidden && sheet.Visibility != SheetVisibility.Visible)
            book.ToFront(sheet);
        else if (before != sheet)
            book.SelectSheets(book.SelectedSheets.Contains(sheet) ? book.SelectedSheets : [sheet], sheet);
        await ActivateAsync(book);
        if (before != sheet)
            await FrontAsync(before, sheet);
    }

    /// <summary>Selects sheets, the first of which comes to the front unless the one there is among them.</summary>
    /// <exception cref="InvalidOperationException">One of the sheets is hidden.</exception>
    public async ValueTask SelectAsync(IReadOnlyList<Worksheet> sheets)
    {
        ArgumentNullException.ThrowIfNull(sheets);
        if (sheets.Count == 0)
            throw new ArgumentException("There is always a sheet selected.", nameof(sheets));
        var book = sheets[0].Workbook;
        var before = book.ActiveSheet;
        var front = sheets.Contains(before) ? before : sheets[0];
        book.SelectSheets(sheets, front);
        if (before != front)
            await FrontAsync(before, front);
    }

    /// <summary>The events of another sheet in front; the workbook has it there already.</summary>
    internal async ValueTask FrontAsync(Worksheet? before, Worksheet sheet)
    {
        if (sheet.Workbook == active)
            SelectedObject = null;
        if (before != null)
            await RaiseAsync(before, "Deactivate", "SheetDeactivate");
        await RaiseAsync(sheet, "Activate", "SheetActivate");
    }

    /// <summary>Selects cells of a sheet, the first of which takes what is typed, and raises SelectionChange.</summary>
    public ValueTask SelectAsync(Worksheet sheet, params RangeRef[] ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        return ranges.Length == 0 ? throw new ArgumentException("There is always something selected.", nameof(ranges)) : SelectAsync(sheet, ranges, ranges[0].First);
    }

    /// <summary>
    /// Selects cells of a sheet, one of which takes what is typed. SelectionChange is raised where other cells are selected than before; another cell among them that takes what is typed is no change
    /// (measured).
    /// </summary>
    public async ValueTask SelectAsync(Worksheet sheet, IReadOnlyList<RangeRef> ranges, CellRef cell)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(ranges);
        var same = SelectedObject == null && sheet.Selection.SequenceEqual(ranges);
        if (!same || sheet.ActiveCell != cell)
            sheet.Select(ranges, cell);
        if (sheet == ActiveSheet)
            SelectedObject = null;
        if (!same && Listens("SelectionChange", "SheetSelectionChange"))
            await RaiseAsync(sheet, "SelectionChange", "SheetSelectionChange", new RangeObject(sheet, [.. ranges]));
    }

    // ---- Sheets that come and go

    /// <summary>A sheet was added and is in front, where another was before: NewSheet of the workbook, then the other's Deactivate and its own Activate.</summary>
    internal async ValueTask AddedAsync(Worksheet sheet, Worksheet? before)
    {
        Pend(sheet.Workbook);
        await RaiseAsync(sheet.Workbook, "NewSheet", "WorkbookNewSheet", ObjectOf(sheet));
        await FrontAsync(before, sheet);
    }

    /// <summary>Attaches the sheet to the machine of its workbook where its copy brought a module of its own.</summary>
    internal void Join(Worksheet sheet)
    {
        if (opened.Find(o => o.Book == sheet.Workbook) is { Machine: { } machine } && sheet.CodeName is { } code && sheet.Workbook.Macros?[code] != null)
            machine.Join(code, ObjectOf(sheet));
    }

    /// <summary>
    /// Deletes a sheet with the events Excel raises: BeforeDelete, Deactivate of the sheet, whether it was in front or not, Activate of the one that takes its place, and the calculation (measured).
    /// </summary>
    /// <exception cref="InvalidOperationException">It is the last sheet that shows, or the workbook is protected.</exception>
    public ValueTask DeleteSheetAsync(Worksheet sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        return DeleteAsync([sheet]);
    }

    /// <summary>Deletes sheets of a workbook together: BeforeDelete comes for each, for the last of them first, the rest once (measured).</summary>
    async ValueTask DeleteAsync(IReadOnlyList<Worksheet> sheets)
    {
        var book = sheets[0].Workbook;
        // What cannot be deleted is refused before anybody hears of it.
        if (book.IsProtected)
            throw new InvalidOperationException("The structure of the workbook is protected.");
        if (!book.Sheets.Any(s => s.Visibility == SheetVisibility.Visible && !sheets.Contains(s)))
            throw new InvalidOperationException("A workbook must keep at least one visible sheet.");
        var ordered = sheets.OrderByDescending(s => s.Index).ToArray();
        foreach (var sheet in ordered)
            await RaiseAsync(sheet, "BeforeDelete", "SheetBeforeDelete");
        var before = book.ActiveSheet;
        await RaiseAsync(sheets.Contains(before) ? before : ordered[^1], "Deactivate", "SheetDeactivate");
        foreach (var sheet in ordered.Where(book.Sheets.Contains))
            book.DeleteSheet(sheet);
        if (book == active && !book.Sheets.Contains(before))
            SelectedObject = null;
        if (book.ActiveSheet != before)
            await RaiseAsync(book.ActiveSheet, "Activate", "SheetActivate");
        await Affected(book);
    }
}
