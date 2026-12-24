using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A dialog sheet of Excel 5 while it is shown: a dialog like those of today, made of the controls on the sheet. What the user does goes to the sheet at once, then the macro of the control
/// runs; what macros change on the sheet shows in the dialog. A button that dismisses ends it with True, the one of the Esc key and the window's cross end it with False.
/// </summary>
sealed class SheetDialog
{
    /// <summary>What the frame drawn on the sheet has beside the inside of the dialog, in points: a line around it, a bar of 15 pixels for the title and a line below that.</summary>
    const double Line = 0.75, Bar = 17 * 0.75;

    readonly ExcelApplication excel;
    readonly SheetDrawing frame;
    readonly Dictionary<FormControl, SheetDrawing> drawings = [];
    long seen;
    bool? result;

    SheetDialog(ExcelApplication excel, Worksheet sheet, VbaMachine machine)
    {
        (this.excel, Sheet, frame) = (excel, sheet, FrameOf(sheet));
        // A box around others lies behind them, wherever it stands in the order of the sheet.
        var shown = sheet.Drawings.Where(d => d.Control is { } control && KindOf(control.Kind) != null).OrderBy(d => d.Control!.Kind == ControlKind.GroupBox ? 0 : 1).ToList();
        Dialog = Dialog.Of(machine.Dialogs, Math.Max(1, frame.Width - 2 * Line), Math.Max(1, frame.Height - Line - Bar), shown.Select(d => KindOf(d.Control!.Kind)!.Value), HearAsync);
        Dialog.Root.Name = sheet.Name;
        for (var i = 0; i < shown.Count; i++)
            drawings.Add(Dialog.Root.Controls[i], shown[i]);
        seen = -1;
        Refresh();
    }

    internal Worksheet Sheet { get; }

    internal Dialog Dialog { get; }

    /// <summary>The frame of the dialog drawn on a sheet.</summary>
    internal static SheetDrawing FrameOf(Worksheet sheet) => sheet.Drawings.FirstOrDefault(static d => d.Control?.Kind == ControlKind.Dialog) ?? throw ExcelErrors.Failed("The sheet has no dialog.");

    static VbaControlKind? KindOf(ControlKind kind) => kind switch
    {
        ControlKind.Button => VbaControlKind.CommandButton,
        ControlKind.Label => VbaControlKind.Label,
        ControlKind.EditBox => VbaControlKind.TextBox,
        ControlKind.CheckBox => VbaControlKind.CheckBox,
        ControlKind.OptionButton => VbaControlKind.OptionButton,
        ControlKind.ListBox => VbaControlKind.ListBox,
        ControlKind.DropDown => VbaControlKind.ComboBox,
        ControlKind.GroupBox => VbaControlKind.Frame,
        ControlKind.ScrollBar => VbaControlKind.ScrollBar,
        ControlKind.Spinner => VbaControlKind.SpinButton,
        _ => null,
    };

    /// <summary>Shows the dialog of a sheet and waits until it is over: whether it was dismissed rather than canceled. The macro of its frame runs before it is seen.</summary>
    /// <param name="excel">The application.</param>
    /// <param name="sheet">The dialog sheet.</param>
    /// <param name="machine">The machine of the macro that shows it.</param>
    internal static async ValueTask<bool> ShowAsync(ExcelApplication excel, Worksheet sheet, VbaMachine machine)
    {
        if (excel.ShownDialogs.Exists(d => d.Sheet == sheet))
            throw ExcelErrors.MethodFailed("Show", "DialogSheet");
        var shown = new SheetDialog(excel, sheet, machine);
        excel.ShownDialogs.Add(shown);
        try
        {
            await shown.ActAsync(shown.frame);
            if (shown.result == null)
                await shown.Dialog.ShowAsync(VbaValue.Missing);
        }
        finally
        {
            excel.ShownDialogs.Remove(shown);
            shown.Dialog.Drop();
        }
        return shown.result ?? false;
    }

    /// <summary>Ends the dialog.</summary>
    internal void End(bool dismissed)
    {
        result ??= dismissed;
        Dialog.Close();
    }

    /// <summary>The control a drawing is in the dialog.</summary>
    internal FormControl? Of(SheetDrawing drawing) => drawings.FirstOrDefault(d => d.Value.Number == drawing.Number).Key;

    /// <summary>The object of the sheet that has the keys, or the button of the Enter key.</summary>
    internal SheetDrawing? Find(Func<FormControl, bool> isIt) => drawings.FirstOrDefault(d => isIt(d.Key)).Value;

    async ValueTask HearAsync(FormControl control, string name)
    {
        if (result != null || !drawings.TryGetValue(control, out var drawing) || drawing.Control is not { } kept)
            return;
        if (kept.Kind == ControlKind.Button)
        {
            if (name != "Click")
                return;
            await ActAsync(drawing);
            if (drawing.Control is { } button && (button.Dismisses || button.IsCancel))
                End(!button.IsCancel);
            return;
        }
        if (name != "Change")
            return;
        switch (kept.Kind)
        {
            case ControlKind.CheckBox:
                kept.State = control.State switch { true => ControlState.On, false => ControlState.Off, _ => ControlState.Mixed };
                break;
            case ControlKind.OptionButton when control.State == true:
                kept.State = ControlState.On;
                break;
            case ControlKind.OptionButton:
                // The one that goes off because of another says nothing of its own.
                return;
            case ControlKind.EditBox:
                kept.Text = control.Edit!.Text;
                break;
            case ControlKind.ListBox when kept.Selection != ListSelection.Single:
                for (var i = 0; i < control.Rows!.Items.Count && i < kept.Items.Count; i++)
                    kept.Select(i + 1, control.Rows.IsSelected(i));
                break;
            case ControlKind.ListBox or ControlKind.DropDown:
                kept.Value = Math.Min(control.Rows!.Index + 1, kept.Items.Count);
                if (kept.IsEditable)
                    OldMembers.KeptText(kept)["Text"] = control.Edit!.Text;
                break;
            case ControlKind.ScrollBar or ControlKind.Spinner:
                kept.Value = (int)control.Bar!.Value;
                break;
        }
        excel.Pend(Sheet.Workbook);
        await ActAsync(drawing);
    }

    /// <summary>Runs the macro of an object, then takes over what it changed.</summary>
    async ValueTask ActAsync(SheetDrawing drawing)
    {
        if (drawing.Macro is { Length: > 0 } macro)
            await excel.ClickAsync(Sheet.Workbook, macro, drawing.Name);
        if (result == null)
            Refresh();
    }

    /// <summary>The dialog shows what the sheet says; nothing is raised by that.</summary>
    internal void Refresh()
    {
        if (seen == Sheet.Workbook.Revision)
            return;
        seen = Sheet.Workbook.Revision;
        Dialog.Root.Caption = frame.Control!.Text;
        foreach (var (control, drawing) in drawings)
        {
            if (drawing.Control is not { } kept)
                continue;
            control.IsMade = false;
            try
            {
                Fill(control, drawing, kept);
            }
            finally
            {
                control.IsMade = true;
            }
        }
        Dialog.Changed(Dialog.Root);
    }

    void Fill(FormControl to, SheetDrawing drawing, SheetControl from)
    {
        Put(to, "Left", drawing.Left - frame.Left - Line);
        Put(to, "Top", drawing.Top - frame.Top - Bar);
        Put(to, "Width", drawing.Width);
        Put(to, "Height", drawing.Height);
        Put(to, "Visible", !drawing.Hidden);
        Put(to, "Enabled", from.Enabled);
        if (from.Kind is ControlKind.Button or ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.Label or ControlKind.GroupBox)
            Put(to, "Caption", from.Text);
        if (from.Kind is ControlKind.Button or ControlKind.CheckBox or ControlKind.OptionButton or ControlKind.Label)
            Put(to, "Accelerator", from.Accelerator?.ToString() ?? "");
        switch (from.Kind)
        {
            case ControlKind.Button:
                Put(to, "Default", from.IsDefault);
                Put(to, "Cancel", from.IsCancel);
                break;
            case ControlKind.CheckBox:
                State();
                break;
            case ControlKind.OptionButton:
                Put(to, "GroupName", "G" + from.Group[0].Drawing.Number.ToString(System.Globalization.CultureInfo.InvariantCulture));
                State();
                break;
            case ControlKind.EditBox:
                Put(to, "MultiLine", from.MultiLine);
                Put(to, "ScrollBars", from.HasScrollBar ? 2 : 0);
                Put(to, "PasswordChar", from.HidesText ? "*" : "");
                Put(to, "Text", from.Text);
                break;
            case ControlKind.ListBox:
                Put(to, "MultiSelect", from.Selection switch { ListSelection.Multiple => 1, ListSelection.Extended => 2, _ => 0 });
                Entries();
                if (from.Selection == ListSelection.Single)
                    Put(to, "ListIndex", from.Value - 1);
                else
                {
                    var chosen = from.SelectedEntries;
                    for (var i = 0; i < to.Rows!.Items.Count; i++)
                    {
                        if (to.Rows.IsSelected(i) != chosen.Contains(i + 1))
                            to.Let("Selected", chosen.Contains(i + 1), i);
                    }
                }
                break;
            case ControlKind.DropDown:
                Put(to, "Style", from.IsEditable ? 0 : 2);
                Put(to, "ListRows", Math.Max(1, from.DropDownLines));
                Entries();
                if (!from.IsEditable || from.Value > 0)
                    Put(to, "ListIndex", from.Value - 1);
                else if (OldMembers.KeptText(from).TryGetValue("Text", out var own))
                    Put(to, "Text", own.ToText());
                break;
            case ControlKind.ScrollBar or ControlKind.Spinner:
                Put(to, "Min", from.Minimum);
                Put(to, "Max", from.Maximum);
                Put(to, "SmallChange", Math.Max(1, from.SmallChange));
                if (from.Kind == ControlKind.ScrollBar)
                    Put(to, "LargeChange", Math.Max(1, from.LargeChange));
                Put(to, "Value", from.Value);
                break;
        }

        void State()
        {
            bool? state = from.State switch { ControlState.On => true, ControlState.Off => false, _ => null };
            if (to.State != state)
                to.Let("Value", state is { } said ? said : VbaValue.Null);
        }

        void Entries()
        {
            var items = from.Items;
            var rows = to.Rows!;
            if (rows.Items.Count == items.Count && Enumerable.Range(0, items.Count).All(i => rows.TextOfRow(i) == items[i]))
                return;
            to.Call("Clear");
            foreach (var item in items)
                to.Call("AddItem", item);
        }
    }

    /// <summary>Gives a control a property that is another there.</summary>
    static void Put(FormControl to, string name, VbaValue value)
    {
        var now = to.Call(name);
        if (value.Kind == VbaKind.Double ? Math.Abs(now.ToDouble() - value.ToDouble()) > 0.01 : now.Kind == VbaKind.Null || now.ToText() != value.ToText())
            to.Let(name, value);
    }
}
