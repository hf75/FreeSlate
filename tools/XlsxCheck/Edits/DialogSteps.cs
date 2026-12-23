using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>Dialog sheets: one made and changed, its controls clicked, the sheet copied, all of it undone, saved and read again.</summary>
sealed class DialogSteps : SmallSteps
{
    public override string Name => "dialogsheets";

    static string Told(Worksheet sheet) => string.Join("; ", sheet.Controls.Select(c => FormattableString.Invariant($"{c.Name} {c.Kind} '{c.Text}' {c.Drawing.Left:0.##},{c.Drawing.Top:0.##} {c.Drawing.Width:0.##}x{c.Drawing.Height:0.##}")));

    public override void Run(string folder)
    {
        var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        var data = book.Sheets[0];
        for (var i = 0; i < 9; i++)
            data[i, 0] = "Entry " + (i + 1);
        book.History.Begin("dialog");
        var sheet = book.AddDialogSheet();
        // As Excel's own (measured): its name, and what stands on it where.
        const string begun = "Dialog 1 Dialog 'Dialogfeldtitel' 68.25,21 262.5x147; Button 2 Button 'OK' 273,42 52.5x15.75; Button 3 Button 'Abbrechen' 273,63 52.5x15.75";
        Is("name of a new dialog sheet", "Dialogfeld1 Dialog False", $"{sheet.Name} {sheet.Kind} {sheet.HasCells}");
        Is("what a new dialog has", begun, Told(sheet));
        Is("the buttons", "True True False, False False True", string.Join(", ", sheet.Controls.Skip(1).Select(c => $"{c.IsDefault} {c.Dismisses} {c.IsCancel}")));
        Is("edges as of plates", true, sheet.Controls.All(c => c.ThreeD));

        book.History.Begin("controls");
        var box = sheet.AddControl(ControlKind.EditBox, 80, 50, 90, 18);
        box.Text = "typed";
        var list = sheet.AddControl(ControlKind.ListBox, 180, 50, 80, 60);
        list.InputRange = "Data!$A$1:$A$9";
        var check = sheet.AddControl(ControlKind.CheckBox, 80, 125, 90, 18);
        check.LinkedCell = "Data!$C$1";
        // Excel puts each on the pixels its places fall into, a list as high as its entries.
        Is("places of controls", "79.5,49.5 90x18; 180,49.5 79.5x61.5; 79.5,124.5 90x18", string.Join("; ", new[] { box, list, check }.Select(c => FormattableString.Invariant($"{c.Drawing.Left:0.##},{c.Drawing.Top:0.##} {c.Drawing.Width:0.##}x{c.Drawing.Height:0.##}"))));
        Is("names of controls", "Edit Box 4, List Box 5, Check Box 6", string.Join(", ", box.Name, list.Name, check.Name));
        Is("text of a check box", "Kontrollkästchen 6", check.Text);
        Is("entries from another sheet", 9, list.Items.Count);
        Refused<InvalidOperationException>("an edit box on a sheet of cells", () => data.AddControl(ControlKind.EditBox, 10, 10, 50, 20));
        Refused<InvalidOperationException>("a cell of a dialog sheet", () => sheet["A1"] = 1);

        box.MultiLine = true;
        box.HasScrollBar = true;
        check.Accelerator = 'K';
        sheet.Controls[1].IsHelp = true;
        Refused<InvalidOperationException>("a list that is a password", () => list.HidesText = true);

        var window = new SheetWindow(sheet, 800, 500);
        var at = window.Bounds(check.Drawing)!.Value;
        var (left, top) = (at.X, at.Y);
        var hit = window.HitTest(left + 10, top + 10);
        Is("the mouse on a check box", ("Check Box 6", ControlPart.Face), (hit.Drawing?.Name, hit.Control));
        Is("the mouse on the grid", WindowPart.None, window.HitTest(5, 5).Part);
        window.Press(left + 10, top + 10);
        window.Release(left + 10, top + 10);
        Is("a click", "On TRUE", $"{check.State} {data["C1"]}");
        Is("what the window shows", true, window.Paint().Items.Count > 0);
        list.Select(3);
        Is("a chosen entry", 3, list.Value);

        book.History.Begin("copy");
        var copy = book.CopySheet(sheet);
        Is("a copied dialog sheet", "Dialogfeld1 (2) Dialog 6", $"{copy.Name} {copy.Kind} {copy.Controls.Count}");
        Is("its controls", Told(sheet), Told(copy));

        book.Save(Path.Combine(folder, "dialogs.xlsx"));
        var again = Workbook.Open(Path.Combine(folder, "dialogs.xlsx"));
        again.Culture = Culture.DeDE;
        var read = again.Sheets[1];
        Is("read again", $"{Told(sheet)} | True True True K 3 On", $"{Told(read)} | {read.Controls[3].MultiLine} {read.Controls[3].HasScrollBar} {read.Controls[1].IsHelp} {read.Controls[5].Accelerator} {read.Controls[4].Value} {read.Controls[5].State}");
        Is("the copy read again", Told(copy), Told(again.Sheets[2]));

        book.History.Undo();
        book.History.Undo();
        Is("controls undone", begun, Told(book.Sheets[1]));
        book.History.Undo();
        Is("the dialog sheet undone", "Data", string.Join(",", book.Sheets.Select(s => s.Name)));
        book.History.Redo();
        book.History.Redo();
        Is("made again", 6, book.Sheets[1].Controls.Count);
        book.DeleteSheet(book.Sheets[1]);
        Is("deleted", 1, book.Sheets.Count);
    }
}
