using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Vba.Library;

// Load, Unload and UserForms.
static partial class VbaStandard
{
    /// <summary>The members of the library's class Global, which programs call without an object.</summary>
    static void DescribeForms(VbaModuleBuilder m)
    {
        m.Sub("Load(Object As Object)", a => DialogStack.Load(a[0]), "Loads a dialog without showing it.");
        m.Sub("Unload(Object As Object)", a => DialogStack.UnloadAsync(a[0]), "Closes a dialog and forgets what is in it.");
        m.Get("UserForms As Object", a => new UserFormsObject(a.Machine.Dialogs), "The dialogs that are loaded.");
    }
}
