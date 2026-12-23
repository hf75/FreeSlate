using FreeSlate.Rendering;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Vba;

/// <summary>
/// The window of a dialog that a macro shows (UserForm.Show).
/// </summary>
public sealed class FormWindow
{
    internal FormWindow(Dialog dialog) => Dialog = dialog;

    internal Dialog Dialog { get; }

    internal void Begin(bool isModal)
    {
    }

    internal void End()
    {
    }

    internal void Touch(FormControl control)
    {
    }

    internal void Place(bool isResized)
    {
    }
}
