using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The dialogs of macros and what they have to do with cells.
public sealed partial class ExcelApplication
{
    static partial void AddForms(VbaMachine machine, Workbook book)
    {
        var excel = Of(book);
        (machine.Cells, machine.Answering) = (new CellBinder(book), excel.AnswerAsync);
        // Its modules may be read anew: nothing is known of them yet.
        excel.knownControls.Remove(machine);
        excel.KnowControls(machine, book);
    }

    /// <summary>
    /// What the user does with a dialog or a control of a sheet is a run as that of a macro is. The cells show at once what it changed, also while a macro waits for its dialog.
    /// It begins no step of the history by itself, for each key typed into a control would be one: that is the program's to do.
    /// </summary>
    async ValueTask AnswerAsync(Func<ValueTask> work)
    {
        if (running++ == 0)
            KeepSettings();
        try
        {
            await work();
        }
        catch (RunFailed failed) when (running == 1)
        {
            ExceptionDispatchInfo.Throw(failed.InnerException!);
            throw;
        }
        finally
        {
            KeepControls();
            SettleAll();
            Ended();
        }
    }

    /// <summary>The dialogs of dialog sheets that are shown, the one in front last.</summary>
    internal List<SheetDialog> ShownDialogs { get; } = [];

    // ---------------------------------------------------------------- controls on sheets

    readonly ConditionalWeakTable<Worksheet, SheetForm> forms = [];

    /// <summary>Whether there ever was one: most workbooks have none.</summary>
    bool hasForms;

    /// <summary>What a machine knows of the controls on the sheets of its workbook.</summary>
    sealed class KnownControls
    {
        internal long Seen = -1;

        /// <summary>The names of a sheet's controls, by the sheet's module.</summary>
        internal readonly Dictionary<string, string> Names = new(StringComparer.OrdinalIgnoreCase);
    }

    readonly ConditionalWeakTable<VbaMachine, KnownControls> knownControls = [];

    /// <summary>The controls on a sheet are members of its module: those that came or went since the last macro are made known before the next one.</summary>
    void KnowControls(VbaMachine machine, Workbook book)
    {
        var known = knownControls.GetValue(machine, static _ => new());
        if (known.Seen == book.Revision || machine.Active.Count > 0)
            return;
        known.Seen = book.Revision;
        foreach (var sheet in book.Sheets)
        {
            if (sheet.CodeName is not { } code || machine.Project[code] == null)
                continue;
            var names = ActiveXControl.On(sheet).Any() && FormOf(sheet, machine) is { } form ? form.Refresh().Dialog.Root.Controls.ConvertAll(c => c.Name).FindAll(VbaTypeNames.IsName) : [];
            var all = string.Join(' ', names);
            if (known.Names.GetValueOrDefault(code, "") == all)
                continue;
            known.Names[code] = all;
            machine.Attach(code, ObjectOf(sheet), VbaType.Of<WorksheetObject>(WorksheetObject.Described.Name, t =>
            {
                foreach (var name in names)
                    t.Get(name + " As Object", o => o.Excel.FormOf(o.Sheet)?.Named(name) ?? throw ExcelErrors.Deleted());
                t.Inherits(WorksheetObject.Described);
            }));
        }
    }

    /// <summary>The ActiveX controls of a sheet as they run.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="caller">What runs them where the sheet's workbook has no macros: those of the workbook that asks.</param>
    internal SheetForm? FormOf(Worksheet sheet, VbaMachine? caller = null)
    {
        var known = Find(sheet.Workbook);
        // While a machine is being made it is the one that asks.
        var machine = known.Machine is { } there && there.Project == known.Book.Macros ? there : caller ?? MachineOf(known);
        if (machine == null)
            return null;
        if (forms.TryGetValue(sheet, out var form) && form.Machine == machine)
            return form;
        form = new SheetForm(sheet, machine, ObjectOf(sheet));
        forms.AddOrUpdate(sheet, form);
        hasForms = true;
        return form;
    }

    /// <summary>The ActiveX controls of a sheet where they run already; null where nobody has asked for them so far.</summary>
    internal SheetForm? KnownFormOf(Worksheet sheet) => hasForms && forms.TryGetValue(sheet, out var form) ? form : null;

    /// <summary>
    /// The ActiveX controls of a sheet at work, for a workbook with macros; null where there are none. They are drawn and get the mouse and the keys as those of a dialog do:
    /// places are points from the left top of the sheet's first cell, <see cref="FormWindow.Render"/> gives the controls alone, to be laid over the picture of the sheet, and
    /// the procedures of the sheet's module hear them (CommandButton1_Click). When the user goes on with the cells, the program says so by <see cref="FormWindow.LeaveAsync"/>.
    /// </summary>
    public FormWindow? ControlsOf(Worksheet sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        return MachineOf(Find(sheet.Workbook)) is { } machine && FormOf(sheet, machine)?.Refresh().Dialog is { Root.Controls.Count: > 0 } dialog ? dialog.Window : null;
    }

    /// <summary>The workbooks get what macros changed in the controls on their sheets.</summary>
    internal void KeepControls()
    {
        if (!hasForms)
            return;
        foreach (var (_, form) in forms)
            form.Keep();
    }

    /// <summary>The open workbook with a name.</summary>
    internal Workbook? Named(string name) => opened.Find(o => string.Equals(NameOf(o.Book), name, StringComparison.OrdinalIgnoreCase))?.Book;

    /// <summary>Whether a dialog that is loaded has a control bound to cells: only then a change of cells has to be looked at.</summary>
    bool HasBoundControls => opened.Exists(o => o.Machine is { HasDialogs: true } machine && machine.Dialogs.Loaded.Exists(d => d.IsBound)) || hasForms && forms.Any(f => f.Value.IsBound);

    /// <summary>
    /// Cells changed: the controls that are bound to some take the new values over at once, before the sheet hears of the change (measured).
    /// </summary>
    async ValueTask ReadBoundAsync()
    {
        foreach (var (sheet, form) in forms.ToArray())
        {
            // Where the user has forbidden the workbook its macros since, nothing of them hears of a cell.
            if (form.IsBound && Find(sheet.Workbook) is var home && (home.AllowsMacros || home.Machine != form.Machine))
                await form.Refresh().Dialog.ReadCellsAsync();
        }
        foreach (var known in opened.ToArray())
        {
            if (known.Machine is not { HasDialogs: true } machine)
                continue;
            foreach (var dialog in machine.Dialogs.Loaded.ToArray())
                await dialog.ReadCellsAsync();
        }
    }

    async ValueTask AffectedBoundAsync(Workbook book)
    {
        await ReadBoundAsync();
        if (Watched().Calculations)
            await CalculatedAsync(book);
    }
}
