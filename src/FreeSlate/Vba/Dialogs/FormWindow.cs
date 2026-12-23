using FreeSlate.Rendering;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba;

/// <summary>Keys held down while the mouse or another key is used, added up as macros are told them.</summary>
[Flags]
public enum FormModifiers
{
    None = 0, Shift = 1, Control = 2, Alt = 4,
}

/// <summary>The buttons of the mouse, numbered as macros are told them.</summary>
public enum FormMouseButton
{
    Left = 1, Right = 2, Middle = 4,
}

/// <summary>The place of the line that blinks before the next letter typed, in points from the left top of a dialog's inside.</summary>
public readonly record struct FormCaret(double Left, double Top, double Height);

/// <summary>
/// The window of a dialog that a macro shows (UserForm.Show). The host of the program gets it by <see cref="IVbaHost.ShowForm"/>, opens a window of its own with the
/// title and the size given here, draws <see cref="Render"/> into it whenever <see cref="Changed"/> is raised, and passes the mouse and the keys on. The
/// controls answer as those of Office do, and the macro hears their events.
/// <para>
/// All places and sizes are points from the left top of the inside, without the frame and the title, which are the host's. While a macro runs that does not let the user
/// in, what the user does waits; the tasks end when it is done. An error of the macro that nobody handled comes out of the task that caused it.
/// </para>
/// </summary>
public sealed class FormWindow
{
    internal FormWindow(Dialog dialog) => Dialog = dialog;

    internal Dialog Dialog { get; }

    /// <summary>The name of the dialog's module: "UserForm1".</summary>
    public string Name => Dialog.Root.Name;

    /// <summary>The title.</summary>
    public string Title => Dialog.Root.Caption;

    /// <summary>The size of the inside.</summary>
    public double Width => FormSizes.PointsOf(FormSizes.SizeOf(Dialog.Root).Width);

    /// <summary>The height of the inside, below the title.</summary>
    public double Height => FormSizes.PointsOf(FormSizes.SizeOf(Dialog.Root).Height);

    /// <summary>Where the window wants to stand, from the left of the screen; the host's to decide where <see cref="StartUpPosition"/> is not 0.</summary>
    public double Left => Dialog.Left;

    /// <summary>Where the window wants to stand, from above.</summary>
    public double Top => Dialog.Top;

    /// <summary>Where it opens: 0 at <see cref="Left"/> and <see cref="Top"/>, 1 in the middle of the program's window, 2 in the middle of the screen, 3 where the system puts it.</summary>
    public int StartUpPosition => Dialog.StartUpPosition;

    /// <summary>Whether the user has to answer it before anything else.</summary>
    public bool IsModal => Dialog.IsModal;

    /// <summary>Whether it is shown; false after the macro hid or unloaded it, or the user closed it.</summary>
    public bool IsOpen => Dialog.IsVisible;

    /// <summary>Something of it changed: what it shows, its title or size, or that it is closed.</summary>
    public event Action<FormWindow>? Changed;

    /// <summary>Tells the host a place the user gave the window, which macros read as Left and Top.</summary>
    public void MovedTo(double left, double top) => (Dialog.Left, Dialog.Top) = (left, top);

    // ---------------------------------------------------------------- what it shows

    /// <summary>The inside of the dialog as drawing commands, as Office draws it.</summary>
    /// <param name="scale">1 for its size at 96 pixels per inch; everything grows with it.</param>
    public PageScene Render(double scale = 1) => FormPainter.Render(Dialog, scale);

    /// <summary>
    /// Where the next letter is typed, in points: the program lets a line of this height blink there, which <see cref="Render"/> leaves out. Null where no text has the
    /// keys, where some of it is selected, or where the place is scrolled out of sight.
    /// </summary>
    public FormCaret? Caret => FormPainter.CaretOf(Dialog);

    /// <summary>The list a combo box has dropped, which may stand out over the edge of the window; null where none is open.</summary>
    public FormList? List => Dialog.Dropped is { } control ? new FormList(this, control) : null;

    /// <summary>The pointer the mouse has over the control it was last moved over, by the numbers of fmMousePointer: 0 the arrow, 3 the one for texts; 99 for <see cref="PointerPicture"/>.</summary>
    public int Pointer => Dialog.Pointer;

    /// <summary>The picture of a pointer of the dialog's own (an icon or a cursor file); empty where it has none.</summary>
    public ReadOnlyMemory<byte> PointerPicture => Dialog.PointerPicture?.Data ?? default;

    /// <summary>The name of the control that has the keys; "" for none.</summary>
    public string Focus => Dialog.Focus?.Name ?? "";

    /// <summary>Whether a control is at a place: over the controls of a sheet the mouse is theirs, beside them the sheet's.</summary>
    public bool IsOver(double x, double y) => Dialog.At(Pixel(x), Pixel(y)) != Dialog.Root;

    /// <summary>The hint of the control under the mouse; "" for none.</summary>
    public string Tip => Dialog.Hovered?.Tip ?? "";

    // ---------------------------------------------------------------- what the user does

    /// <summary>The host shows the window in front of others, or the user went back to it: the program hears Activate, another dialog Deactivate.</summary>
    public ValueTask ActivateAsync() => Dialog.DoAsync(Dialog.ComeToFrontAsync);

    /// <summary>A button of the mouse goes down.</summary>
    /// <param name="x">The place, in points from the left of the inside.</param>
    /// <param name="y">The place, from above.</param>
    /// <param name="button">The button.</param>
    /// <param name="modifiers">The keys held down.</param>
    /// <param name="clicks">2 where it is the second time in a row, a double click.</param>
    public ValueTask PressAsync(double x, double y, FormMouseButton button = FormMouseButton.Left, FormModifiers modifiers = FormModifiers.None, int clicks = 1) =>
        Dialog.DoAsync(() => Dialog.PressAsync(Pixel(x), Pixel(y), button, modifiers, clicks));

    /// <summary>The mouse moves, with a button held down or without.</summary>
    public ValueTask MoveAsync(double x, double y, FormModifiers modifiers = FormModifiers.None) => Dialog.DoAsync(() => Dialog.MoveAsync(Pixel(x), Pixel(y), modifiers));

    /// <summary>The button goes up again.</summary>
    public ValueTask ReleaseAsync(double x, double y, FormMouseButton button = FormMouseButton.Left, FormModifiers modifiers = FormModifiers.None) =>
        Dialog.DoAsync(() => Dialog.ReleaseAsync(Pixel(x), Pixel(y), button, modifiers));

    /// <summary>The wheel is turned over a place: so many lines down, or up below 0.</summary>
    public ValueTask WheelAsync(double x, double y, int lines) => Dialog.DoAsync(() => Dialog.WheelAsync(Pixel(x), Pixel(y), lines));

    /// <summary>
    /// After how many milliseconds <see cref="RepeatAsync"/> is to be called while the button is held down: an arrow of a scroll bar or a spin button goes on, a
    /// text or a list is scrolled. 0 where nothing repeats.
    /// </summary>
    public int RepeatDelay => Dialog.RepeatDelay;

    /// <summary>What is held down with the mouse goes one step further.</summary>
    public ValueTask RepeatAsync() => Dialog.DoAsync(Dialog.RepeatAsync);

    /// <summary>
    /// A key goes down: the number Windows and macros know it by (vbKeyTab 9, vbKeyReturn 13, vbKeyF4 115, letters and digits by their capital). What it types
    /// comes by <see cref="TextAsync"/> after it, and that it goes up by <see cref="KeyUpAsync"/>, which some controls answer to.
    /// </summary>
    public ValueTask KeyAsync(int key, FormModifiers modifiers = FormModifiers.None) => Dialog.DoAsync(() => Dialog.KeyAsync(key, modifiers));

    /// <summary>A key goes up.</summary>
    public ValueTask KeyUpAsync(int key, FormModifiers modifiers = FormModifiers.None) => Dialog.DoAsync(() => Dialog.KeyUpAsync(key, modifiers));

    /// <summary>Letters are typed.</summary>
    public ValueTask TextAsync(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return Dialog.DoAsync(() => Dialog.TextAsync(text));
    }

    /// <summary>
    /// The user goes on elsewhere, with the cells of a sheet: the control that has the keys is left (LostFocus). For the controls of a sheet; a dialog has the keys until
    /// it is closed.
    /// </summary>
    public ValueTask LeaveAsync() => Dialog.Document == null ? default : Dialog.DoAsync(Dialog.GoAwayAsync);

    /// <summary>The user closes the window by its cross: the macro may refuse (QueryClose); <see cref="IsOpen"/> tells.</summary>
    public ValueTask CloseAsync() => Dialog.DoAsync(() => Dialog.UnloadAsync(0));

    static int Pixel(double points) => (int)Math.Floor(Math.Clamp(points, -1e6, 1e6) * 4 / 3 + 1e-6);

    // ---------------------------------------------------------------- what the dialog tells

    internal void Touch(FormControl control)
    {
        if (Dialog.IsVisible)
            Changed?.Invoke(this);
    }

    internal void Place(bool isResized) => Touch(Dialog.Root);

    internal void End() => Changed?.Invoke(this);
}

/// <summary>
/// The list of a combo box that is open. It is drawn over the dialog, and over what lies beside it where it does not fit in: the host shows it in a window of its own without a frame.
/// What the mouse does over it goes to the dialog's window as anything else, by places counted from the inside of that.
/// </summary>
public sealed class FormList
{
    readonly FormWindow window;
    readonly FormControl control;

    internal FormList(FormWindow window, FormControl control) => (this.window, this.control) = (window, control);

    /// <summary>Its left edge, in points from the left of the dialog's inside.</summary>
    public double Left => FormSizes.PointsOf(FormSizes.ListInWindow(control).X);

    /// <summary>Its upper edge.</summary>
    public double Top => FormSizes.PointsOf(FormSizes.ListInWindow(control).Y);

    public double Width => FormSizes.PointsOf(FormSizes.ListInWindow(control).Width);

    public double Height => FormSizes.PointsOf(FormSizes.ListInWindow(control).Height);

    /// <summary>The list as drawing commands.</summary>
    public PageScene Render(double scale = 1) => FormPainter.RenderList(window.Dialog, control, scale);
}
