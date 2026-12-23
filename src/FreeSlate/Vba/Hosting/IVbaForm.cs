namespace FreeSlate.Vba;

/// <summary>
/// A dialog of a program as Load, Unload and UserForms need it. The objects that stand behind modules of the kind Form (see
/// <see cref="VbaMachine.Attach(string, VbaType, Func{VbaMachine, VbaObject})"/>) implement it; what does not is refused by those two with error 361.
/// </summary>
public interface IVbaForm
{
    /// <summary>"Load form": makes what the dialog shows without showing it, where that is not done yet, and adds it to <see cref="VbaMachine.LoadedForms"/>.</summary>
    ValueTask Load();

    /// <summary>"Unload form": closes the dialog and takes it out of <see cref="VbaMachine.LoadedForms"/>; it stays where its QueryClose refuses.</summary>
    ValueTask Unload();
}

public sealed partial class VbaMachine
{
    /// <summary>The dialogs that are loaded: what a program sees as UserForms, in this order. Who makes them keeps the list.</summary>
    public IList<VbaObject> LoadedForms { get; } = [];

    /// <summary>An object as a program knows it: for one that stands behind a form's module the form.</summary>
    internal VbaObject Seen(VbaObject form) => forms.GetValueOrDefault(form.Identity) ?? form;
}
