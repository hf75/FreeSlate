using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The dialogs of macros and what they have to do with cells.
public sealed partial class ExcelApplication
{
    static partial void AddForms(VbaMachine machine, Workbook book) => machine.Cells = new CellBinder(book);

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
