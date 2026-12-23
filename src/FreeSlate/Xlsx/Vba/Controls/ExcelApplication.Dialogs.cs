using System.Runtime.ExceptionServices;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The dialogs of macros and what they have to do with cells.
public sealed partial class ExcelApplication
{
    static partial void AddForms(VbaMachine machine, Workbook book) => (machine.Cells, machine.Answering) = (new CellBinder(book), Of(book).AnswerAsync);

    /// <summary>
    /// What the user does with a dialog is a run as that of a macro is. The cells show at once what it changed, also while a macro waits for its dialog.
    /// </summary>
    async ValueTask AnswerAsync(Func<ValueTask> work)
    {
        running++;
        try
        {
            await work();
        }
        catch (EventFailed failed) when (running == 1)
        {
            ExceptionDispatchInfo.Throw(failed.InnerException!);
            throw;
        }
        finally
        {
            SettleAll();
            Ended();
        }
    }

    /// <summary>The open workbook with a name.</summary>
    internal Workbook? Named(string name) => opened.Find(o => string.Equals(NameOf(o.Book), name, StringComparison.OrdinalIgnoreCase))?.Book;

    /// <summary>Whether a dialog that is loaded has a control bound to cells: only then a change of cells has to be looked at.</summary>
    bool HasBoundControls => opened.Exists(o => o.Machine is { HasDialogs: true } machine && machine.Dialogs.Loaded.Exists(d => d.IsBound));

    /// <summary>
    /// Cells changed: the controls that are bound to some take the new values over at once, before the sheet hears of the change (measured).
    /// </summary>
    async ValueTask ReadBoundAsync()
    {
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
