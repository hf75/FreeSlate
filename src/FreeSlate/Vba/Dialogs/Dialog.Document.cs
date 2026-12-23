using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// The ActiveX controls of a document, a sheet of Excel. They stand in no dialog, but the mouse, the keys and what follows from them work as in one. What is different: the Tab
// key and the arrows do not go from one to the other, there is neither a default button nor an update (a cell a control is bound to gets each change at once), and coming and
// going are told as GotFocus and LostFocus. Excel could not be asked: it does not start ActiveX controls by itself; this is as Microsoft documents it.
sealed partial class Dialog
{
    /// <summary>The object of the document, whose module has the controls' procedures; null for a dialog.</summary>
    internal VbaObject? Document { get; }

    /// <summary>What is to be done after the user did something with the controls.</summary>
    internal Func<ValueTask>? Settled { get; init; }

    /// <summary>The controls that changed since their document was told.</summary>
    internal HashSet<FormControl> Touched { get; } = [];

    internal Dialog(DialogStack all, VbaObject document, ICellBinder? cells)
    {
        (this.all, Cells, Document) = (all, cells, document);
        Root = new FormControl(this, VbaControlKind.Form);
        Window = new FormWindow(this);
        (IsLoaded, IsVisible, wasShown) = (true, true, true);
    }

    /// <summary>Puts a control on the document, or takes over anew what its file says of it. Nothing is raised.</summary>
    /// <param name="old">The control as it was; null for a new one.</param>
    /// <param name="design">What the file says.</param>
    /// <param name="type">The control's members for programs.</param>
    /// <param name="name">Its name on the document.</param>
    /// <param name="cell">The cell it is bound to, as text; empty for none.</param>
    /// <param name="rows">The cells its list comes from; empty for none.</param>
    internal FormControl Put(FormControl? old, VbaControl design, VbaType type, string name, string cell, string rows)
    {
        var control = old ?? new FormControl(this, design.Kind, type);
        control.IsMade = false;
        if (old == null)
            Root.Put(control);
        control.Begin(design);
        (control.Name, control.CellSource) = (name, cell);
        if (control.Rows is { } list)
            list.Source = rows;
        try
        {
            control.Rows?.Read();
            if (cell.Length > 0 && Cells != null)
                control.ReadCellAsync(Cells.Read(cell)).GetAwaiter().GetResult();
        }
        catch (VbaException)
        {
            // What names no cells gives nothing.
        }
        (control.IsMade, control.IsChanged, control.IsDesigned) = (true, false, true);
        return control;
    }

    /// <summary>Takes a control away that its document has no more. Nothing is raised.</summary>
    internal void Leave(FormControl control)
    {
        control.IsMade = false;
        Root.Take(control);
        Touched.Remove(control);
        if (Focus == control)
            Focus = null;
        if (Dropped == control)
            Dropped = null;
        if (Hovered == control)
            Hovered = null;
    }

    /// <summary>A control's event as the document's module hears it.</summary>
    async ValueTask TellAsync(VbaObject document, FormControl control, string name, VbaValue[] arguments)
    {
        switch (name)
        {
            case "BeforeUpdate" or "AfterUpdate":
                return;
            case "Enter" or "Exit":
                await all.Machine.RaiseAsync(document, control.Name, Nobody.Instance, name == "Enter" ? "GotFocus" : "LostFocus");
                return;
            case "Change" when control.CellSource.Length > 0 && !control.IsReading:
                await control.UpdateAsync();
                break;
        }
        await all.Machine.RaiseAsync(document, control.Name, control, name, arguments);
    }

    /// <summary>The user goes on with the document: no control has the keys any more.</summary>
    internal async ValueTask GoAwayAsync()
    {
        await CloseListAsync();
        if (Root.Active is not { } active || !await active.LeaveAsync())
            return;
        (Root.Active, Focus) = (null, null);
        active.Show();
    }
}
