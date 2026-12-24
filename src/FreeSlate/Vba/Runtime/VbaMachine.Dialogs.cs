using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Vba;

// The dialogs (UserForms) of the machine's programs.
public sealed partial class VbaMachine
{
    DialogStack? dialogs;

    internal DialogStack Dialogs => dialogs ??= new DialogStack(this);

    /// <summary>Whether a dialog is loaded.</summary>
    internal bool HasDialogs => dialogs is { Loaded.Count: > 0 };

    /// <summary>What the program does around everything the user does with a dialog; null for nothing.</summary>
    internal Func<Func<ValueTask>, ValueTask>? Answering { get; set; }

    /// <summary>The cells controls are bound to by ControlSource and RowSource; null where the host has none.</summary>
    internal ICellBinder? Cells { get; set; }

    /// <summary>
    /// Says of the project's forms what stands behind them: dialogs of what was designed. A host that has attached a module's form itself keeps its own.
    /// </summary>
    void AddForms(List<VbaLibrary> libraries)
    {
        var has = false;
        foreach (var module in Project.Modules)
        {
            if (module.Kind != VbaModuleKind.Form)
                continue;
            has = true;
            if (attached.TryGetValue(module.Name, out var there) && there.Type.Library != FormsLibrary.Library)
                continue;
            var type = FormsLibrary.TypeOf(module.Name, module.Form);
            attached[module.Name] = new Attached(type, null, machine => Loaded(machine, module.Form, type)) { Controls = ControlsOf(module) };
        }
        if (has && !libraries.Exists(l => l.Name.Equals(FormsLibrary.Library.Name, StringComparison.OrdinalIgnoreCase)))
            libraries.Add(FormsLibrary.Library);
    }

    /// <summary>A dialog as it was designed, with what the cells have that its controls are bound to.</summary>
    static FormControl Loaded(VbaMachine machine, VbaForm? design, VbaType type)
    {
        var dialog = new Dialog(machine.Dialogs, design ?? throw VbaErrors.Raise(VbaErrors.CannotCreate), type, machine.Cells);
        dialog.Bind();
        return dialog.Root;
    }

    /// <summary>The object of a form's class a host's object belongs to.</summary>
    internal VbaInstance? InstanceOf(VbaObject made) => forms.GetValueOrDefault(made.Identity);

    /// <summary>Whether the Initialize of an object still runs.</summary>
    internal bool IsBeginning(VbaInstance made) => made.Class.Initialize is { } first && active.Exists(run => run.Runs(first, made));

    /// <summary>
    /// Ends an object of a form's class though variables may still hold it, as Unload does: its Terminate runs, and its variables are as at the beginning
    /// (measured: a program that still holds the dialog reads them empty).
    /// </summary>
    internal async ValueTask EndAsync(VbaInstance gone, bool isTold)
    {
        if (gone.IsTerminated)
            return;
        gone.IsTerminated = true;
        if (isTold && gone.Class.Terminate is { } last)
            await FinishAsync(Begin(last, gone, []));
        Terminate(gone);
        for (var i = 0; i < gone.Fields.Length; i++)
            gone.Fields[i] = gone.Class.Variables[i].Type.Initial;
    }
}

sealed partial class Execution
{
    /// <summary>Whether a procedure of an object is among those that run.</summary>
    public bool Runs(Procedure procedure, VbaInstance made)
    {
        for (var i = 0; i < count; i++)
        {
            if (frames[i].Procedure == procedure && ReferenceEquals(stack.Slots[frames[i].Base + Me].o, made))
                return true;
        }
        return false;
    }
}
