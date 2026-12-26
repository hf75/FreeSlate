using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Vba.Forms;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>
/// The ActiveX controls of a sheet while macros run. They are made of what the file says as soon as a macro or the user needs one, and follow the workbook: what an undo or a
/// program changes in the file's parts is taken over with the next use, and what macros and the user change goes there when they are done.
/// </summary>
sealed class SheetForm
{
    /// <summary>A control with what its file said when it was made or written last.</summary>
    readonly record struct Known(FormControl Control, VbaControl Design, byte[] Own, byte[]? Data);

    readonly Worksheet sheet;
    readonly Dictionary<int, Known> controls = [];
    long seen = -1, read = -1;

    /// <param name="sheet">The sheet.</param>
    /// <param name="machine">What runs the macros that hear the controls.</param>
    /// <param name="document">The sheet as macros know it.</param>
    internal SheetForm(Worksheet sheet, VbaMachine machine, VbaObject document)
    {
        (this.sheet, Machine) = (sheet, machine);
        Dialog = new Dialog(machine.Dialogs, document, new ControlBinder(sheet));
    }

    /// <summary>The controls of a sheet whose macros do not run, or that has none: they do what the user does with them, and nobody hears of it.</summary>
    internal static SheetForm Quiet(Worksheet sheet)
    {
        var machine = new VbaMachine(new VbaProject(), new Alone(), sheet.Workbook.Culture) { Fonts = sheet.Workbook.Fonts };
        var form = new SheetForm(sheet, machine, Nobody.Instance) { isQuiet = true };
        machine.Answering = form.AnswerAsync;
        return form;
    }

    bool isQuiet;

    sealed class Nobody : VbaObject
    {
        static readonly VbaType Described = VbaType.Of<Nobody>("Worksheet", _ => { });

        public static readonly Nobody Instance = new();

        public override VbaType Type => Described;
    }

    /// <summary>What stands around controls without macros: what is copied out of a text can be put into another.</summary>
    sealed class Alone : IVbaHost
    {
        string? copied;

        public ValueTask<string?> ReadClipboard() => new(copied);

        public ValueTask WriteClipboard(string text)
        {
            copied = text;
            return default;
        }
    }

    /// <summary>What the user does with controls nobody hears of goes into the workbook at once.</summary>
    async ValueTask AnswerAsync(Func<ValueTask> work)
    {
        try
        {
            await work();
        }
        catch (VbaException)
        {
            // A cell a control is bound to is not there any more: no macro has to hear of it.
        }
        catch (InvalidOperationException)
        {
            // The cell refused the value: the controls are as their file says again.
            foreach (var (id, known) in controls.ToList())
            {
                if (Dialog.Touched.Remove(known.Control))
                    controls[id] = known with { Own = [] };
            }
            (seen, read) = (-1, -1);
            throw;
        }
        Keep();
    }

    /// <summary>
    /// Takes over what changed in the workbook since the last time, the values of bound cells with it where no application tells of them. That alone changes nothing in the workbook.
    /// </summary>
    internal SheetForm Follow()
    {
        Refresh();
        if (!isQuiet || read == sheet.Workbook.Revision || !IsBound || Dialog.Touched.Count > 0)
            return this;
        read = sheet.Workbook.Revision;
        // Nobody hears of it, so nothing is waited for.
        Dialog.ReadCellsAsync().GetAwaiter().GetResult();
        Dialog.Touched.Clear();
        return this;
    }

    /// <summary>The control with the number of its shape; null for none.</summary>
    internal FormControl? Find(int id) => controls.TryGetValue(id, out var known) ? known.Control : null;

    /// <summary>Whether a control has another value than its file says: the cell it is bound to got one.</summary>
    internal bool IsOther(int id) => controls.TryGetValue(id, out var known) && known.Control.CellSource.Length > 0
        && SheetControlTypes.Told(known.Control).FirstOrDefault(t => t.Name == "Value") is { Name: not null, Value: var value } && known.Design.HasProperty("Value") && !Equals(known.Design["Value"], value);

    internal VbaMachine Machine { get; }

    internal Dialog Dialog { get; }

    /// <summary>Whether a control is bound to cells.</summary>
    internal bool IsBound => Dialog.IsBound;

    /// <summary>The control an object of the sheet is; null for one that is none, or one of another program.</summary>
    internal FormControl? Of(SheetDrawing drawing) =>
        drawing is { ActiveX: not null, Kept.Id: var id } ? (Refresh().controls.TryGetValue(id, out var there) || IsNew() && controls.TryGetValue(id, out there) ? there.Control : null) : null;

    /// <summary>The control with a name.</summary>
    internal FormControl? Named(string name) => Refresh().Find(name) ?? (IsNew() ? Find(name) : null);

    FormControl? Find(string name) => Dialog.Root.Controls.Find(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Looks for controls that came to the sheet since others were changed, which the workbook does not have so yet: it gets that first. Whether there was something to look for.
    /// </summary>
    bool IsNew()
    {
        if (Dialog.Touched.Count == 0)
            return false;
        Keep();
        seen = -1;
        Refresh();
        return true;
    }

    /// <summary>The object of the sheet a control is; null after it was deleted.</summary>
    internal SheetDrawing? DrawingOf(FormControl control)
    {
        foreach (var (id, there) in controls)
        {
            if (there.Control == control)
                return ActiveXControl.On(sheet).FirstOrDefault(d => d.Kept?.Id == id);
        }
        return null;
    }

    /// <summary>Takes over what changed in the workbook since the last time.</summary>
    internal SheetForm Refresh()
    {
        if (seen == sheet.Workbook.Revision || Dialog.Touched.Count > 0)
            return this;
        seen = sheet.Workbook.Revision;
        var left = new HashSet<int>(controls.Keys);
        var (right, bottom) = (0, 0);
        foreach (var drawing in ActiveXControl.On(sheet))
        {
            if (drawing is not { ActiveX: { Bytes: var (own, data) } active, Kept.Id: var id })
                continue;
            var known = controls.GetValueOrDefault(id);
            if (known.Control == null || !ReferenceEquals(known.Own, own) || !ReferenceEquals(known.Data, data) || known.Control.CellSource != active.LinkedCell || (known.Control.Rows?.Source ?? "") != active.InputRange)
            {
                if (active.Control is not { Kind: not VbaControlKind.Other } design)
                    continue;
                controls[id] = known = new(Dialog.Put(known.Control, design, SheetControlTypes.Of(design.Kind), drawing.Name, active.LinkedCell, active.InputRange), design, own, data);
            }
            left.Remove(id);
            var control = known.Control;
            (control.Name, control.IsVisible) = (drawing.Name, !drawing.Hidden);
            (control.X, control.Y) = (FormControl.Measure(drawing.Left), FormControl.Measure(drawing.Top));
            (control.Width, control.Height) = (control.OwnWidth, control.OwnHeight) = (FormControl.Measure(drawing.Width), FormControl.Measure(drawing.Height));
            control.Before = (control.X, control.Y, control.Width, control.Height);
            (right, bottom) = (Math.Max(right, control.X + control.Width), Math.Max(bottom, control.Y + control.Height));
        }
        foreach (var gone in left)
        {
            Dialog.Leave(controls[gone].Control);
            controls.Remove(gone);
        }
        (Dialog.Root.Width, Dialog.Root.Height) = (right, bottom);
        return this;
    }

    /// <summary>Gives the workbook what macros and the user changed in the controls.</summary>
    internal void Keep()
    {
        if (Dialog.Touched.Count == 0)
            return;
        var touched = Dialog.Touched.ToHashSet();
        Dialog.Touched.Clear();
        foreach (var (id, known) in controls.ToList())
        {
            var (control, design) = (known.Control, known.Design);
            if (!touched.Contains(control) || ActiveXControl.On(sheet).FirstOrDefault(d => d.Kept?.Id == id) is not { ActiveX: { } active } drawing)
                continue;
            try
            {
                Give(control, design, active, drawing);
            }
            catch (Exception refused) when (refused is InvalidOperationException or ArgumentException)
            {
                // A protected sheet, or what the file cannot hold: the control is as its file says with the next use.
                controls[id] = known with { Own = [] };
                continue;
            }
            if (active.Bytes is var (own, data) && active.Control is { } now)
                controls[id] = new(control, now, own, data);
        }
        // What could not be given is looked at anew.
        seen = controls.Values.Any(k => k.Own.Length == 0) ? -1 : sheet.Workbook.Revision;
    }

    /// <summary>Gives an object of the sheet what of its control is other than its file says.</summary>
    static void Give(FormControl control, VbaControl design, ActiveXControl active, SheetDrawing drawing)
    {
        var others = SheetControlTypes.Told(control).Where(t => design.HasProperty(t.Name) && !Equals(design[t.Name], t.Value)).ToList();
        var font = design.Font is { } was && SheetControlTypes.Told(control.Font, was) is var now && now != was ? now : null;
        if (others.Count > 0 || font != null)
        {
            active.Change(file =>
            {
                foreach (var (name, value) in others)
                    file[name] = value;
                if (font != null)
                    file.Font = font;
            });
        }
        if (drawing.Hidden == control.IsVisible)
            drawing.Hidden = !control.IsVisible;
        if ((control.X, control.Y, control.Width, control.Height) != control.Before)
        {
            (drawing.Left, drawing.Top) = (FormControl.Points(control.X), FormControl.Points(control.Y));
            (drawing.Width, drawing.Height) = (FormControl.Points(control.Width), FormControl.Points(control.Height));
            control.Before = (control.X, control.Y, control.Width, control.Height);
        }
    }
}
