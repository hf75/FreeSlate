using FreeSlate.Vba;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// Dialogs of macro sheets: DIALOG.BOX with its table, and the dialog sheets with the commands for their controls.
sealed partial class MacroSheetRun
{
    const string DialogCommands = "DIALOG.BOX SHOW.DIALOG HIDE.DIALOG SET.CONTROL.VALUE SET.DIALOG.DEFAULT SET.DIALOG.FOCUS ADD.LIST.ITEM REMOVE.LIST.ITEM SET.LIST.ITEM SELECT.LIST.ITEM";

    async ValueTask<VbaValue?> DialogCommandAsync(string name, Arguments a)
    {
        switch (name)
        {
            case "DIALOG.BOX":
                return await DialogBoxAsync(await a.At(0));
            case "SHOW.DIALOG":
                {
                    var wanted = (await a.Text(0)).Split(']')[^1].Trim('\'');
                    var sheet = FrontBook.Sheets.FirstOrDefault(s => s.Kind == SheetKind.Dialog && s.Name.Equals(wanted, StringComparison.OrdinalIgnoreCase))
                        ?? Now.Sheet.Workbook.Sheets.FirstOrDefault(s => s.Kind == SheetKind.Dialog && s.Name.Equals(wanted, StringComparison.OrdinalIgnoreCase)) ?? throw ExcelErrors.Invalid();
                    return await SheetDialog.ShowAsync(excel, sheet, excel.DialogMachine(sheet.Workbook));
                }
            case "HIDE.DIALOG":
                ShownDialog().End(!await a.Flag(0));
                return true;
            case "SET.DIALOG.DEFAULT":
                await Put(excel.ObjectOf(DialogSheet()), "DefaultButton", await a.Text(0));
                return true;
            case "SET.DIALOG.FOCUS":
                await Put(excel.ObjectOf(DialogSheet()), "Focus", await a.Text(0));
                return true;
            case "SET.CONTROL.VALUE":
                await Put(ChosenControl(), "Value", await a.Value(0));
                return true;
            case "ADD.LIST.ITEM":
                await Do(ChosenControl(), "AddItem", await a.Text(0), a.Has(1) ? await a.Whole(1) : VbaValue.Missing);
                return true;
            case "REMOVE.LIST.ITEM":
                if (await a.Whole(0) < 1)
                    throw ExcelErrors.Invalid();
                await Do(ChosenControl(), "RemoveItem", await a.Whole(0), await a.Whole(1, 1));
                return true;
            case "SET.LIST.ITEM":
                await PutAt(ChosenControl(), "List", await a.Text(0), await a.Whole(1));
                return true;
            case "SELECT.LIST.ITEM":
                {
                    var list = ChosenControl();
                    if (((IDrawn)list).Drawings[0].Control is { Kind: ControlKind.ListBox, Selection: not ListSelection.Single })
                        await PutAt(list, "Selected", await a.Flag(1, true), await a.Whole(0));
                    else
                        await Put(list, "Value", await a.Flag(1, true) ? await a.Whole(0) : 0);
                    return true;
                }
            default:
                return null;
        }
    }

    SheetDialog ShownDialog() => excel.ShownDialogs is [.., var shown] ? shown : throw ExcelErrors.Invalid();

    /// <summary>The dialog sheet whose dialog is shown, else the one in front.</summary>
    Worksheet DialogSheet() => excel.ShownDialogs is [.., var shown] ? shown.Sheet : excel.ActiveSheet is { Kind: SheetKind.Dialog } sheet ? sheet : throw ExcelErrors.Invalid();

    /// <summary>The control the commands for controls work on: the selected one, or in a dialog the one whose macro runs.</summary>
    VbaObject ChosenControl()
    {
        if (excel.ShownDialogs is [.., var shown] && excel.Caller is { IsText: true } caller && shown.Sheet.Drawings.FirstOrDefault(d => d.Name == caller.ToText()) is { Control: not null } clicked)
            return OldObject.Of(clicked);
        return ChosenObject is IDrawn { Drawings: [{ Control: not null }, ..] } ? ChosenObject : throw ExcelErrors.Invalid();
    }

    /// <summary>
    /// DIALOG.BOX: shows the dialog a table describes and gives the number of the button that ended it, FALSE where it was canceled or the table is none. What the user chose stands
    /// in the table's last column; of an array a copy with it is given back. DIALOG.BOX(FALSE) takes away one that an item left open, which none is here: it comes anew with the next call.
    /// </summary>
    async ValueTask<VbaValue> DialogBoxAsync(VbaValue given)
    {
        var cells = given.AsObject as RangeObject;
        var array = (cells?.Call("Value2") ?? given).AsArray;
        if (array is not { Rank: 2 } || array.Upper() == array.Lower() || array.Upper(1) - array.Lower(1) != 6)
            return false;
        VbaValue[][] rows = [.. Enumerable.Range(array.Lower(), array.Upper() - array.Lower() + 1).Select(r => Enumerable.Range(array.Lower(1), 7).Select(c => array[r, c]).ToArray())];
        var (chosen, answers) = await TableDialog.ShowAsync(excel, cells?.Sheet ?? Now.Sheet, rows, source => EntriesAsync(cells?.Sheet ?? Now.Sheet, source));
        if (chosen is not { } button)
            return false;
        if (cells == null)
        {
            var copy = array.Copy();
            foreach (var (row, value) in answers)
                copy[copy.Lower() + row, copy.Upper(1)] = value;
            return VbaValue.Array(copy);
        }
        foreach (var (row, value) in answers)
        {
            var at = new RangeObject(cells.Sheet, new RangeRef(new CellRef(cells.Area.First.Row + row, cells.Area.First.Column + 6)));
            if (cells.Sheet.Kind == SheetKind.Macro)
                await SetValueAsync(at, value);
            else
                await Put(at, "Value2", value);
        }
        return VbaValue.Double(button);
    }

    /// <summary>The lines of a list by the text that says where they stand: cells by numbers, a name, or an array.</summary>
    async ValueTask<string[]> EntriesAsync(Worksheet sheet, string source)
    {
        VbaValue lines;
        try
        {
            // Cells without a sheet are those of the sheet the table is on.
            lines = (CellsIn(source, new RangeObject(sheet, new RangeRef(new CellRef(0, 0)))) ?? throw ExcelErrors.Mismatch()).Call("Value2");
        }
        catch (VbaException)
        {
            lines = await excel.Excel4Async(source);
        }
        return lines.AsArray is { } all ? [.. Enumerable.Range(0, all.Length).Select(all.ElementAt).Where(v => !v.IsEmpty).Select(v => v.ToText())] : lines.IsError ? [] : [lines.ToText()];
    }
}
