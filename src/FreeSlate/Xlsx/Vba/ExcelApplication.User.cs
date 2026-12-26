using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What the user does. A program that shows workbooks calls these methods for his commands: they do them through the engine, or are told how the program does, and call the procedures of events in the order Excel has. What a
// program does by itself through the engine raises no event.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// The user typed a text into a cell: it is entered (<see cref="Worksheet.Enter(int, int, string)"/>), formulas are calculated, Calculate and Change are raised.
    /// </summary>
    /// <exception cref="FormatException">The text is a formula Excel does not take.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected and the cell locked.</exception>
    public async ValueTask EnterAsync(Worksheet sheet, CellRef cell, string text)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        await ChangeAsync(sheet, [new RangeRef(cell)], () => sheet.Enter(cell.Row, cell.Column, text));
        await RunAssignedAsync("OnEntry", sheet, sheet.Workbook, this);
    }

    /// <summary>
    /// The user does something else with cells: pastes, clears, fills, inserts rows. The program does it, and all that follows is as for something typed.
    /// <para>
    /// While the procedures run, Application.Undo takes the command back, as macros do that compare the new value with the old one. The program's own steps (<see cref="Workbook.History"/>) are used for that: it begins one
    /// before it calls this, and what the macros change becomes part of it.
    /// </para>
    /// </summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="cells">The cells that are changed, which procedures are told (Target).</param>
    /// <param name="command">What changes them.</param>
    public async ValueTask ChangeAsync(Worksheet sheet, IReadOnlyList<RangeRef> cells, Action command)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(cells);
        ArgumentNullException.ThrowIfNull(command);
        var book = sheet.Workbook;
        Find(book);
        (undoing, repeating) = (null, null);
        var history = book.History;
        var isOwn = !history.IsKept && Listens("Change", "SheetChange");
        var charts = ChartsShown();
        if (isOwn)
            history.Begin();
        try
        {
            command();
            RangeRef[] target = [.. cells];
            done = (sheet, target, book.Stamp);
            await Changed(sheet, target);
            await DrawnAnewAsync(charts);
        }
        finally
        {
            if (isOwn)
            {
                history.Clear();
                done = null;
            }
        }
    }

    /// <summary>Adds an empty sheet as the user does: it comes to the front with NewSheet, Deactivate and Activate.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="before">The sheet it stands before; the one in front where none is given.</param>
    /// <exception cref="InvalidOperationException">The structure of the workbook is protected.</exception>
    public async ValueTask<Worksheet> AddSheetAsync(Workbook book, Worksheet? before = null)
    {
        Find(book);
        var front = book.ActiveSheet;
        var sheet = book.AddSheet(before ?? front);
        book.SelectSheets([sheet], sheet);
        await AddedAsync(sheet, front);
        return sheet;
    }

    /// <summary>The user clicked a cell twice: BeforeDoubleClick, and the macro Excel calls for it since old times (OnDoubleClick).</summary>
    /// <returns>True where a macro took the click for its own: the program does not let him edit the cell then.</returns>
    public async ValueTask<bool> DoubleClickAsync(Worksheet sheet, CellRef cell)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (await RefusedAsync(sheet, "BeforeDoubleClick", "SheetBeforeDoubleClick", new RangeObject(sheet, new RangeRef(cell))))
            return true;
        if (!assigned.ContainsKey((sheet, "OnDoubleClick")) && !assigned.ContainsKey((this, "OnDoubleClick")))
            return false;
        await RunAssignedAsync("OnDoubleClick", sheet, this);
        return true;
    }

    /// <summary>The user clicked a cell with the right button: BeforeRightClick.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="cells">The cells that are selected; the one clicked where it is none of them.</param>
    /// <returns>True where a macro refused it: the program shows no menu then.</returns>
    public ValueTask<bool> RightClickAsync(Worksheet sheet, params RangeRef[] cells)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(cells);
        return RefusedAsync(sheet, "BeforeRightClick", "SheetBeforeRightClick", new RangeObject(sheet, cells));
    }

    /// <summary>The user clicked a link: SelectionChange for where it leads, and FollowHyperlink (measured in this order). Links out of the workbook are the host's (<see cref="IExcelHost.Follow"/>).</summary>
    public async ValueTask FollowAsync(Worksheet sheet, Hyperlink link)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(link);
        await FollowAsync(sheet, new HyperlinkObject(new CellLink(new RangeObject(sheet, link.Range))), link.Address ?? "", link.Location ?? "", false);
    }

    /// <summary>Goes where a link of a sheet leads and raises FollowHyperlink, whoever follows it (measured for macros and for the user).</summary>
    internal async ValueTask FollowAsync(Worksheet sheet, HyperlinkObject link, string address, string place, bool newWindow)
    {
        await FollowAsync(sheet.Workbook, address, place, newWindow);
        await RaiseAsync(sheet, "FollowHyperlink", "SheetFollowHyperlink", link);
    }

    /// <summary>The user wants all open workbooks calculated (F9): Calculate of each sheet that had something to calculate, and AfterCalculate.</summary>
    public ValueTask CalculateAsync() => CalculateAsync([.. opened], false);

    // ---- Undoing

    /// <summary>What the user did last, by the cells he changed and how far the workbook was changed then: Application.Undo takes it back as long as nothing else was changed.</summary>
    (Worksheet Sheet, RangeRef[] Cells, object Stamp)? done;

    /// <summary>What a macro wants to be called for Undo and for Repeat, with the words for it (OnUndo, OnRepeat).</summary>
    (string Text, string Macro, Workbook? From)? undoing, repeating;

    /// <summary>What the command Undo is called after a macro that can take back what it did ("Undo sorting"); null where none said so.</summary>
    public string? UndoText => undoing?.Text;

    /// <summary>The same for the command Repeat.</summary>
    public string? RepeatText => repeating?.Text;

    internal void SetUndo(string text, string macro, Workbook? from)
    {
        undoing = (text, macro, from);
        Host.SettingChanged(this, "OnUndo");
    }

    internal void SetRepeat(string text, string macro, Workbook? from)
    {
        repeating = (text, macro, from);
        Host.SettingChanged(this, "OnRepeat");
    }

    /// <summary>
    /// The user wants the last step undone: the macro that offered to do it is called (Application.OnUndo), else the workbook's last step goes (<see cref="History.Undo"/>) and what reads of it is calculated.
    /// </summary>
    /// <returns>False where there was nothing to undo.</returns>
    public async ValueTask<bool> UndoAsync(Workbook book)
    {
        Find(book);
        if (undoing is { } own)
        {
            undoing = null;
            await RunNamedAsync(own.Macro, own.From);
            return true;
        }
        if (!book.History.Undo())
            return false;
        done = null;
        FunctionsChanged();
        await Affected(book);
        return true;
    }

    /// <summary>
    /// Application.Undo: takes back what the user did last, with the events of a change. What macros changed cannot be undone by it, nor what he did before they changed something (measured: 1004).
    /// </summary>
    internal async ValueTask UndoneAsync()
    {
        if (done is not { } last || last.Sheet.Workbook.Application != this || !last.Stamp.Equals(last.Sheet.Workbook.Stamp) || !last.Sheet.Workbook.History.Undo())
            throw ExcelErrors.MethodFailed("Undo", "Application");
        done = null;
        await Changed(last.Sheet, last.Cells);
    }

    /// <summary>Repeats what the user did last, where a macro said how (Application.OnRepeat); else nothing happens (measured of Application.Repeat).</summary>
    public async ValueTask RepeatAsync()
    {
        if (repeating is { } own)
            await RunNamedAsync(own.Macro, own.From);
    }

    // ---- Leaving

    /// <summary>Whether a macro has ended Excel (Application.Quit), which happens once no macro runs any more.</summary>
    internal bool IsQuitting { get; private set; }

    internal void Quit() => IsQuitting = true;

    /// <summary>Closes all workbooks after a macro ended Excel, each with its events and questions, and tells the host; one that stays open keeps Excel.</summary>
    async ValueTask LeaveAsync()
    {
        IsQuitting = false;
        foreach (var known in opened.ToArray())
        {
            if (opened.Contains(known) && !await CloseAsync(known.Book, null, null))
                return;
        }
        Host.Quit(this);
    }
}
