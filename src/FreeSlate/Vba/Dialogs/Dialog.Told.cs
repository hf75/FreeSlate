using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// A dialog that no module has: a program makes it of controls it keeps elsewhere, a dialog sheet of Excel 5, and hears itself what happens to them.
sealed partial class Dialog
{
    /// <summary>Who hears the events of the controls instead of a module; null for the dialogs of modules.</summary>
    internal Func<FormControl, string, ValueTask>? Heard { get; private init; }

    /// <summary>A dialog of controls that are empty yet, whose events somebody else hears.</summary>
    /// <param name="all">The dialogs of the machine that shows it.</param>
    /// <param name="width">The width of its inside, in points.</param>
    /// <param name="height">The height of its inside.</param>
    /// <param name="kinds">What controls it has, the first one behind the others; they are called C1, C2 …</param>
    /// <param name="heard">Hears a control and the name of its event.</param>
    internal static Dialog Of(DialogStack all, double width, double height, IEnumerable<VbaControlKind> kinds, Func<FormControl, string, ValueTask> heard)
    {
        var dialog = new Dialog(all, VbaForm.Of(width, height, kinds), FormsLibrary.UserForm, null) { Heard = heard };
        dialog.Bind();
        return dialog;
    }
}
