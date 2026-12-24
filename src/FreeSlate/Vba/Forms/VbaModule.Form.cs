using FreeSlate.Opc;

namespace FreeSlate.Vba;

// The dialog of a module.
public sealed partial class VbaModule
{
    /// <summary>What the file has of the dialog, or what was written of it last.</summary>
    CompoundStorage? designer;

    VbaForm? form;

    /// <summary>What the dialog writes as long as nobody changes it: not always what the file has, which may hold bytes that say nothing.</summary>
    CompoundStorage? asRead;

    /// <summary>
    /// For the module of a dialog ("UserForm") the dialog with its controls; null for others. It is read when it is first asked for. After
    /// something was taken back in the workbook's history it is to be asked for anew.
    /// </summary>
    /// <exception cref="InvalidDataException">The file's dialog is damaged. It is saved as it is.</exception>
    public VbaForm? Form
    {
        get
        {
            if (form == null && designer != null)
            {
                form = VbaForm.Read(this, designer);
                asRead = form.Write(designer.Name);
            }
            form?.Open?.TakeOver();
            return form;
        }
    }

    /// <summary>For a dialog the storage its designer keeps it in.</summary>
    internal CompoundStorage? Designer
    {
        get
        {
            form?.Open?.TakeOver();
            if (form != null && form.Write(designer!.Name) is var now && !now.Same(asRead!))
                designer = asRead = now;
            return designer;
        }
        set
        {
            if (ReferenceEquals(value, designer) && ReferenceEquals(value, Designer))
                return;
            (designer, form, asRead) = (value, null, null);
        }
    }
}
