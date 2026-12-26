using FreeSlate.Vba.Forms;
using FreeSlate.Xlsx;

namespace FreeSlate.Vba.Dialogs;

/// <summary>
/// A dialog that is loaded: its controls, its window, and when it comes and goes. The order of events is that of Excel 16, measured with the questions in
/// tests/corpus/xlsx/questions/vba/vbaforms/01-life.bas.
/// </summary>
sealed partial class Dialog : IFormSite
{
    /// <summary>What the system's frame takes of the window beside its inside, in points: 16 and 39 pixels at 96 to the inch (measured).</summary>
    internal const double FrameWidth = 12, FrameHeight = 29.25;

    readonly DialogStack all;
    int numbers;
    bool isClosing, wasShown;

    internal Dialog(DialogStack all, VbaForm design, VbaType type, ICellBinder? cells)
    {
        (this.all, Cells) = (all, cells);
        Root = new FormControl(this, VbaControlKind.Form, type);
        Root.Begin(design);
        Root.Caption = design["Caption"] as string ?? "";
        (StartUpPosition, ShowsModal) = ((int)design["StartUpPosition"]!, design["ShowModal"] is not false);
        (IsRightToLeft, HasHelpButton, HasHelp) = (design["RightToLeft"] is true, design["WhatsThisButton"] is true, design["WhatsThisHelp"] is true);
        // The file has the place of the inside, the program the one of the window; only a dialog placed by hand keeps what was designed (measured: -3.75 and -1.5).
        (Left, Top) = StartUpPosition == 0 ? (FormControl.Points(FormControl.Measure(design.Left)) - 3.75, FormControl.Points(FormControl.Measure(design.Top)) - 1.5) : (-3.75, -1.5);
        Remember();
        Window = new FormWindow(this);
        all.Loaded.Add(this);
        IsLoaded = true;
    }

    public VbaMachine? Machine => all.Machine;

    public ICellBinder? Cells { get; }

    public VbaObject? Outside => Document;

    public BookFonts Fonts => all.Machine.Faces;

    internal DialogStack Stack => all;

    /// <summary>The dialog itself, which holds the controls.</summary>
    internal FormControl Root { get; }

    internal FormWindow Window { get; }

    internal bool IsLoaded { get; private set; }

    internal bool IsVisible { get; private set; }

    internal bool IsModal { get; private set; }

    /// <summary>Whether its Initialize unloaded it: whoever asked for it gets error 91 (measured).</summary>
    internal bool EndedEarly { get; private set; }

    /// <summary>The object of the program the dialog belongs to: an instance of the module's class.</summary>
    internal VbaInstance? Instance => all.Machine.InstanceOf(Root);

    internal int StartUpPosition;
    internal double Left, Top;
    internal bool ShowsModal, IsRightToLeft, HasHelpButton, HasHelp;

    internal int NextNumber() => ++numbers;

    /// <summary>Takes over the values of cells and lists from cells: they are there when Initialize begins, and nothing is raised (measured).</summary>
    internal void Bind()
    {
        foreach (var control in Root.All.ToList())
        {
            try
            {
                control.Rows?.Read();
                // A list box chooses the row of its cell only when it is shown or cells change (measured: ListIndex is -1 in Initialize).
                if (control.CellSource.Length > 0 && Cells != null && control is not { Rows: not null, Edit: null })
                    control.ReadCellAsync(Cells.Read(control.CellSource)).GetAwaiter().GetResult();
            }
            catch (VbaException)
            {
                // A source that names no cells any more gives nothing.
            }
        }
        foreach (var control in Root.All.Append(Root))
            (control.IsMade, control.IsChanged) = (true, false);
    }

    /// <summary>Whether a control of it is bound to cells.</summary>
    internal bool IsBound => Root.All.Any(c => c.CellSource.Length > 0 || c.Rows is { IsBound: true });

    /// <summary>Cells changed somewhere: controls bound to some whose value is another now take it over.</summary>
    internal async ValueTask ReadCellsAsync()
    {
        if (Cells == null)
            return;
        foreach (var control in Root.All.Where(c => c.CellSource.Length > 0 || c.Rows is { IsBound: true }).ToList())
        {
            try
            {
                control.Rows?.ReadAgain();
                if (control.CellSource.Length > 0 && !control.IsReading)
                    await control.ReadCellAsync(Cells.Read(control.CellSource));
            }
            catch (VbaException e) when (e.Number == FormErrors.BadValue)
            {
                // The cells are gone.
            }
        }
    }

    // ---------------------------------------------------------------- events

    /// <summary>What a program hears of a control only by the dialog's procedures, not by variables: they come from what holds it.</summary>
    static readonly HashSet<string> OfHolder = ["Enter", "Exit", "BeforeUpdate", "AfterUpdate"];

    sealed class Nobody : VbaObject
    {
        static readonly VbaType Described = VbaType.Of<Nobody>("Object", _ => { });

        public static readonly Nobody Instance = new();

        public override VbaType Type => Described;
    }

    public async ValueTask RaiseAsync(FormControl control, string name, params VbaValue[] arguments)
    {
        if (!IsLoaded || Design != null)
            return;
        if (Heard is { } heard)
        {
            await heard(control, name);
            return;
        }
        if (control.Kind == VbaControlKind.Page)
        {
            // The events of a page are the multipage's, with the number of the page.
            if (control.Holder is not { } strip)
                return;
            (arguments, control) = ([strip.Controls.IndexOf(control), .. arguments], strip);
        }
        if (Document is { } document)
        {
            if (control != Root)
                await TellAsync(document, control, name, arguments);
        }
        else if (control == Root)
            await all.Machine.RaiseAsync(Root, name, arguments);
        else if (!control.IsDesigned)
        {
            if (!OfHolder.Contains(name))
                await all.Machine.RaiseAsync(control, name, arguments);
        }
        else
            await all.Machine.RaiseAsync(Root, control.Name, OfHolder.Contains(name) ? Nobody.Instance : control, name, arguments);
    }

    public void Changed(FormControl control)
    {
        if (Document != null)
            Touched.Add(control);
        Window.Touch(control);
    }

    // ---------------------------------------------------------------- coming and going

    /// <summary>
    /// Shows the dialog: at once its first control gets the focus; Layout and Activate come with the next events the program
    /// lets in, for a modal one at once, for others with DoEvents or when the program ends (measured). A modal one is waited for.
    /// </summary>
    internal async ValueTask ShowAsync(VbaValue mode)
    {
        if (!IsLoaded)
            throw FormErrors.Raise(FormErrors.Gone);
        if (Design != null)
            throw VbaErrors.Raise(VbaErrors.NoSuchMember);
        var isModal = mode.IsMissing ? ShowsModal : all.Machine.Region.ToLong(mode) switch { 0 => false, 1 => true, _ => throw VbaErrors.Invalid() };
        if (IsVisible)
        {
            if (isModal)
                throw VbaErrors.Raise(400);
            return;
        }
        if (!isModal && all.Modal != null)
            throw VbaErrors.Raise(401);
        // The host may refuse to show anything: then nothing happened.
        IsModal = isModal;
        all.Machine.Host.ShowForm(Window);
        (IsVisible, all.Front) = (true, this);
        foreach (var list in Root.All.Where(c => c is { Rows: not null, Edit: null }))
            list.Seen();
        if (!wasShown && IsBound)
            await ReadCellsAsync();
        if (Root.Active == null)
            await EnterFirstAsync();
        if (!wasShown)
            all.Post(BeginAsync);
        wasShown = true;
        all.Post(ActivateAsync);
        if (isModal)
            await all.WaitAsync(this);
    }

    /// <summary>What comes with the first events once the dialog is seen: its holders are laid out, then what the program gave the active control before counts as updated (measured).</summary>
    async ValueTask BeginAsync()
    {
        if (!IsVisible)
            return;
        await LayoutAsync();
        if (Focus is { IsChanged: true } first)
            await first.UpdateAsync();
    }

    async ValueTask LayoutAsync()
    {
        IsLayingOut = true;
        foreach (var page in Root.All.Where(c => c.Kind == VbaControlKind.Page && c.IsSeen).ToList())
            await page.RaiseAsync("Layout");
        await Root.RaiseAsync("Layout");
        foreach (var frame in Root.All.Where(c => c.Kind == VbaControlKind.Frame).ToList())
            await frame.RaiseAsync("Layout");
        IsLayingOut = false;
    }

    ValueTask ActivateAsync() => IsVisible ? Root.RaiseAsync("Activate") : default;

    /// <summary>Hides the dialog; it stays loaded, and nothing is raised. Whoever waits for a modal one goes on when the procedure that hid it is over.</summary>
    internal void Hide()
    {
        if (!IsLoaded)
            throw FormErrors.Raise(FormErrors.Gone);
        Close();
    }

    internal void Close()
    {
        if (!IsVisible)
            return;
        CloseList();
        IsVisible = false;
        if (all.Front == this)
            all.Front = all.Loaded.FindLast(d => d.IsVisible);
        Window.End();
    }

    /// <summary>
    /// Unloads the dialog. Measured: QueryClose with the number of the reason (0 the cross of the window, 1 the program), which may refuse; the update and the Exit
    /// of the active control, then the Exit of those active in frames and pages; Terminate.
    /// </summary>
    internal async ValueTask UnloadAsync(int reason)
    {
        if (!IsLoaded || isClosing)
            return;
        var arguments = new[] { VbaValue.Integer(0), VbaValue.Integer((short)reason) };
        isClosing = true;
        try
        {
            await Root.RaiseAsync("QueryClose", arguments);
            if (all.Machine.Region.ToLong(arguments[0]) != 0)
                return;
            await CloseListAsync();
            if (Root.Active is { } active)
                await active.LeaveAsync();
            foreach (var holder in Root.All.Where(c => c is { View: not null, Active: not null }).ToList())
                await holder.Active!.RaiseAsync("Exit", new ReturnValue(ReturnValue.OfBoolean, false));
        }
        finally
        {
            isClosing = false;
        }
        if (!IsLoaded)
            return;
        var instance = Instance;
        EndedEarly = instance != null && all.Machine.IsBeginning(instance);
        Close();
        // Unloaded by its own Initialize it hears no Terminate (measured).
        if (instance != null)
            await all.Machine.EndAsync(instance, !EndedEarly);
        Drop();
    }

    /// <summary>The dialog is no more: its window is closed, its controls are empty (measured: a program that still holds it reads empty texts).</summary>
    internal void Drop()
    {
        Close();
        IsLoaded = false;
        all.Loaded.Remove(this);
        foreach (var control in Root.All)
        {
            control.IsMade = false;
            control.Edit?.Take("", 0, 0);
            control.Rows?.Items.Clear();
        }
    }

    /// <summary>A program gave the dialog another size: the window is told.</summary>
    internal void Placed(bool isResized) => Window.Place(isResized);
}
