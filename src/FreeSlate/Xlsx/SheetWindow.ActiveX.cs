using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx;

// The ActiveX controls of the sheet at work in its window: the mouse over them, the keys for the one that has them, and what they look like meanwhile. They answer as the
// controls of dialogs do, whose behavior was measured; the Excel at hand starts none on sheets.
public sealed partial class SheetWindow
{
    /// <summary>What the mouse button holds: a control, its place in the window, and the pixels of the controls' own that stands for.</summary>
    readonly record struct Grasp(SheetForm Form, FormControl Control, WindowRect Place, FormArea Area, FormMouseButton Button = FormMouseButton.Left)
    {
        /// <summary>A place of the window in the controls' own pixels, also beside the control.</summary>
        public (int X, int Y) At(double x, double y) =>
            (Area.X + (int)Math.Floor(Math.Clamp((x - Place.X) * Area.Width / Math.Max(Place.Width, 0.01), -1e6, 1e6) + 1e-6), Area.Y + (int)Math.Floor(Math.Clamp((y - Place.Y) * Area.Height / Math.Max(Place.Height, 0.01), -1e6, 1e6) + 1e-6));
    }

    Grasp? grasped;

    /// <summary>The controls of a sheet whose macros do not run.</summary>
    SheetForm? quiet;

    /// <summary>The lists and texts that were worked in this window: what they are scrolled to only the window knows.</summary>
    readonly HashSet<int> worked = [];

    /// <summary>
    /// Whether the ActiveX controls of the sheet are objects to be chosen, moved and sized, as in Excel's design mode. Otherwise the mouse works them:
    /// <see cref="Press"/> takes it, and the control has the keys (<see cref="Key"/>) until the user goes on with the cells.
    /// </summary>
    public bool DesignMode { get; set; }

    /// <summary>
    /// What macros still do that the last press, key or letter called: one that shows a dialog or waits for an answer is not over when the method that called it returns. Done
    /// where nothing is left; an error of the macro that nobody handled comes out of it.
    /// </summary>
    public Task Answering { get; private set; } = Task.CompletedTask;

    /// <summary>The application that allows the workbook its macros; null for none.</summary>
    ExcelApplication? Macros => Sheet.Workbook.Application is { } excel && excel.AllowsMacros(Sheet.Workbook) ? excel : null;

    /// <summary>The controls as they run: with the macros of the workbook where an application allows them (<see cref="ExcelApplication.EnableMacros"/>), else by themselves.</summary>
    SheetForm Form => Running ?? (quiet ??= SheetForm.Quiet(Sheet));

    SheetForm? Running => Macros is { } excel && excel.ControlsOf(Sheet) != null ? excel.FormOf(Sheet) : null;

    /// <summary>The form whose control has the keys, or has dropped its list. None is made for the question: that comes with every place the mouse goes to.</summary>
    SheetForm? Keyed => (Macros?.KnownFormOf(Sheet) ?? quiet) is { Dialog: { } dialog } form && (dialog.Focus != null || dialog.Dropped != null) ? form : null;

    static bool HasActiveX(WindowLayout at) => at.Device.Drawings?.Anchors.Exists(static a => a.Kept is { Kind: KeptKind.ActiveX }) == true;

    /// <summary>The ActiveX control that has the keys: the one last clicked, until the user goes on with the cells; null for none.</summary>
    public SheetDrawing? Focus => Keyed is { Dialog.Focus: { } control } form ? form.DrawingOf(control) : null;

    /// <summary>
    /// Where the line blinks before the next letter that is typed into an ActiveX control, which <see cref="Paint"/> leaves to the program; null where no text has the keys, or
    /// some of it is selected.
    /// </summary>
    public WindowRect? Caret
    {
        get
        {
            if (Keyed is not { Dialog.Focus: { } control } form || FormPainter.CaretOf(form.Dialog) is not { } caret || PlaceOf(form, control) is not { } place)
                return null;
            var area = FormSizes.InWindow(control);
            var (across, down) = (place.Width / Math.Max(1, area.Width), place.Height / Math.Max(1, area.Height));
            return new WindowRect(place.X + (caret.Left / 0.75 - area.X) * across, place.Y + (caret.Top / 0.75 - area.Y) * down, Math.Max(1, Math.Round(dpi / 96)), caret.Height / 0.75 * down);
        }
    }

    WindowRect? PlaceOf(SheetForm form, FormControl control) => form.DrawingOf(control) is { } drawing ? Bounds(drawing) : null;

    // ---------------------------------------------------------------- the mouse

    /// <summary>The list a combo box has dropped, with its place in the window; null for none.</summary>
    Grasp? DroppedList
    {
        get
        {
            if (Keyed is not { Dialog.Dropped: { } control } form || PlaceOf(form, control) is not { } place)
                return null;
            var (area, scale) = (FormSizes.ListInWindow(control), Current.Device.Percent / 100);
            return new Grasp(form, control, new WindowRect(place.X, place.Bottom, area.Width * scale, area.Height * scale), area);
        }
    }

    static FormModifiers Held(bool shift, bool ctrl, bool alt = false) => (shift ? FormModifiers.Shift : 0) | (ctrl ? FormModifiers.Control : 0) | (alt ? FormModifiers.Alt : 0);

    /// <summary>A button of the mouse goes down over the dropped list of a combo box; false beside it.</summary>
    bool PressDropped(double x, double y, FormModifiers keys, FormMouseButton button)
    {
        grasped = null;
        if (DroppedList is not { } list || !list.Place.Contains(x, y))
            return false;
        Writable(list.Control);
        grasped = list with { Button = button };
        var (across, down) = list.At(x, y);
        Work(list.Form, d => d.PressAsync(across, down, button, keys, 1));
        return true;
    }

    /// <summary>The button goes down over a control, which gets the keys; beside all of them the one that has them loses them, and the press is the program's.</summary>
    bool PressActiveX(WindowHit hit, double x, double y, FormModifiers keys, bool twice, FormMouseButton button)
    {
        if (DesignMode || hit.Part != WindowPart.Drawing || (hit.Member ?? hit.Drawing) is not { ActiveX: { } active } drawing || Form is not { } form || form.Of(drawing) is not { } control || Bounds(drawing) is not { } place)
        {
            Leave();
            return false;
        }
        if (!active.Enabled)
            return true;
        // A text can be gone to and copied where it cannot be changed, and only the left button changes anything.
        if (control.Edit == null && button == FormMouseButton.Left)
            Writable(control);
        var hold = new Grasp(form, control, place, FormSizes.InWindow(control), button);
        (grasped, var (across, down)) = (hold, hold.At(x, y));
        worked.Add(drawing.Kept!.Id);
        Work(form, d => d.PressAsync(across, down, button, keys, twice ? 2 : 1));
        return true;
    }

    /// <summary>The mouse moves over controls or holds one; null where they have nothing to do with it.</summary>
    bool? MoveActiveX(double x, double y)
    {
        if (grasped is { } hold)
        {
            var (across, down) = hold.At(x, y);
            return Work(hold.Form, d => d.MoveAsync(across, down, FormModifiers.None));
        }
        if (DroppedList is { } list && list.Place.Contains(x, y))
        {
            var (across, down) = list.At(x, y);
            var row = list.Form.Dialog.DroppedRow;
            Work(list.Form, d => d.MoveAsync(across, down, FormModifiers.None));
            return list.Form.Dialog.DroppedRow != row;
        }
        // Only macros want to know what the mouse comes over.
        if (DesignMode || Macros == null || !HasActiveX(Current) || HitTest(x, y) is not { Part: WindowPart.Drawing } hit || (hit.Member ?? hit.Drawing) is not { ActiveX: not null } drawing
            || Running is not { } form || form.Of(drawing) is not { } control || Bounds(drawing) is not { } place)
            return null;
        var (right, below) = new Grasp(form, control, place, FormSizes.InWindow(control)).At(x, y);
        return Work(form, d => d.MoveAsync(right, below, FormModifiers.None));
    }

    /// <summary>The button goes up; false where it held no control.</summary>
    bool ReleaseActiveX(double x, double y)
    {
        if (grasped is not { } hold)
            return false;
        grasped = null;
        var (across, down) = hold.At(x, y);
        Work(hold.Form, d => d.ReleaseAsync(across, down, hold.Button, FormModifiers.None));
        return true;
    }

    /// <summary>
    /// The wheel turns over the dropped list of a combo box, or over a list or a text of several lines, which scroll by three lines a notch as those of dialogs do here. Null where
    /// no control has anything to scroll.
    /// </summary>
    bool? WheelActiveX(double x, double y, int notches)
    {
        var lines = 3 * Math.Clamp(notches, -10_000, 10_000);
        if (DroppedList is { } list)
            return Work(list.Form, d => d.WheelAsync(list.Area.X, list.Area.Y, lines));
        if (DesignMode || !HasActiveX(Current) || HitTest(x, y) is not { Part: WindowPart.Drawing } hit || (hit.Member ?? hit.Drawing) is not { ActiveX.Enabled: true } drawing
            || Form is not { } form || form.Of(drawing) is not { } control || Bounds(drawing) is not { } place)
            return null;
        var holder = control;
        while (holder != null && !Dialog.Scrolls(holder))
            holder = holder.Holder;
        if (holder == null)
            return null;
        worked.Add(drawing.Kept!.Id);
        var (across, down) = new Grasp(form, control, place, FormSizes.InWindow(control)).At(x, y);
        return Work(form, d => d.WheelAsync(across, down, lines));
    }

    // ---------------------------------------------------------------- the keys

    /// <summary>
    /// A key goes down while an ActiveX control has the keys: the number Windows and macros know it by (13 for Enter, 46 for Del, letters and digits by their capital). What it types
    /// comes by <see cref="Type"/> after it, and that it goes up by <see cref="KeyUp"/>: the space bar clicks a button then. True where a control has it; otherwise it is the
    /// program's. A program begins a step of the workbook's History before it, or lets what is typed into one control be one step.
    /// </summary>
    /// <exception cref="InvalidOperationException">The control's cell cannot take what the key makes of its value: it is locked on a protected sheet.</exception>
    public bool Key(int key, bool shift = false, bool ctrl = false, bool alt = false) => Keys(d => d.KeyAsync(key, Held(shift, ctrl, alt)));

    /// <summary>A key goes up while an ActiveX control has the keys.</summary>
    public bool KeyUp(int key, bool shift = false, bool ctrl = false, bool alt = false) => Keys(d => d.KeyUpAsync(key, Held(shift, ctrl, alt)));

    /// <summary>Letters are typed into the ActiveX control that has the keys; false where none has.</summary>
    /// <exception cref="InvalidOperationException">The control's cell is locked on a protected sheet.</exception>
    public bool Type(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        if (Keyed?.Dialog.Focus is { Edit: not null } control)
            Writable(control);
        return Keys(d => d.TextAsync(text));
    }

    bool Keys(Func<Dialog, ValueTask> use)
    {
        if (Keyed is not { Dialog.Focus: not null } form)
            return false;
        Work(form, use);
        return true;
    }

    /// <summary>The user goes on with the cells: the ActiveX control that has the keys loses them, and an open list closes. A press beside the controls does that by itself.</summary>
    public void Leave()
    {
        if (Keyed is { } form)
            Work(form, d => d.GoAwayAsync());
    }

    // ---------------------------------------------------------------- what they do

    /// <summary>
    /// Lets the controls do something, macros with them; whether something of them looks otherwise now. What a macro leaves open goes on in <see cref="Answering"/>.
    /// </summary>
    bool Work(SheetForm form, Func<Dialog, ValueTask> use)
    {
        form.Follow();
        var changed = false;
        void Changed(FormWindow _) => changed = true;
        form.Dialog.Window.Changed += Changed;
        try
        {
            var work = form.Dialog.DoAsync(() => use(form.Dialog));
            if (work.IsCompleted)
                work.GetAwaiter().GetResult();
            else
                Answering = Answering.IsCompleted ? work.AsTask() : Task.WhenAll(Answering, work.AsTask());
        }
        finally
        {
            form.Dialog.Window.Changed -= Changed;
        }
        return changed;
    }

    /// <summary>Refuses to change a control whose cell is locked on a protected sheet, as one of a form does; any other changes there too.</summary>
    void Writable(FormControl control)
    {
        if (control.CellSource.Length > 0 && ControlCells.Find(Sheet, control.CellSource) is var (there, cells) && !there.CanEdit(cells.Row, cells.Column))
            throw new InvalidOperationException(Refusals.Protected);
    }

    // ---------------------------------------------------------------- what they look like

    /// <summary>
    /// What draws the controls that look otherwise than the pictures their file has: the one that has the keys or is pressed, a list that was scrolled, one whose cell got another
    /// value. Null where the sheet has none.
    /// </summary>
    Func<int, (List<SceneItem> Items, int Width, int Height)?>? Live(WindowLayout at)
    {
        if (!HasActiveX(at))
            return null;
        // Without anyone who worked them only a cell can have changed one.
        if ((Running ?? quiet) is not { } form)
        {
            if (!ActiveXControl.On(Sheet).Any(static d => d.ActiveX is { LinkedCell.Length: > 0 }))
                return null;
            form = Form;
        }
        form.Follow();
        return id =>
        {
            if (form.Find(id) is not { } control || !IsLive(form, id, control))
                return null;
            var (width, height) = FormSizes.SizeOf(control);
            return width > 0 && height > 0 ? (FormPainter.RenderAlone(control, 1).Items, width, height) : null;
        };
    }

    bool IsLive(SheetForm form, int id, FormControl control) =>
        form.Dialog.Focus == control || form.Dialog.Dropped == control || grasped?.Control == control || form.IsOther(id)
        || worked.Contains(id) && (control.Edit?.IsMultiLine ?? control.Rows != null);

    /// <summary>The list a combo box has dropped, over all else in the window.</summary>
    IEnumerable<SceneItem> DroppedItems(WindowLayout at)
    {
        if (DroppedList is not { } list)
            yield break;
        var (css, scale) = (at.Device.Point * 96 / 72, at.Device.Percent / 100);
        yield return new TransformItem(Matrix.Translate(list.Place.X * css, list.Place.Y * css).Then(Matrix.Scale(scale * css, scale * css)), FormPainter.RenderList(list.Form.Dialog, list.Control, 1).Items);
    }
}
