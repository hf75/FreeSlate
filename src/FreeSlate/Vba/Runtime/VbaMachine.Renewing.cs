using FreeSlate.Vba.Compiling;
using FreeSlate.Vba.Dialogs;

namespace FreeSlate.Vba;

// Programs that change the project they belong to, or that of another machine, while something of it runs.
public sealed partial class VbaMachine
{
    /// <summary>
    /// The project was changed. While nothing of it runs the next run reads it anew; while something does, modules that are new or changed are there at once for what is called
    /// from now on (Application.Run, UserForms.Add, events), and a module that runs goes on with its old code until the last run has ended.
    /// </summary>
    internal void TakeChanges()
    {
        if (program == null || active.Count == 0)
        {
            program = null;
            return;
        }
        var controls = attached.Where(a => a.Value.Create != null).ToDictionary(a => a.Key, a => a.Value.Controls, StringComparer.OrdinalIgnoreCase);
        // This attaches the project's dialogs as they are now.
        var libraries = Gather();
        if (!program.Renew(libraries, module => active.Exists(run => run.Runs(module)), source => source.Kind == VbaModuleKind.Form && controls.GetValueOrDefault(source.Name, "") != ControlsOf(source), module =>
            {
                if (attached.GetValueOrDefault(module.Name) is { } what)
                    (module.BaseType, module.Host, module.CreateBase) = (what.Type, what.Document, what.Create);
            }))
            return;
        documents.Clear();
        foreach (var module in program.Modules)
        {
            if (module.Host != null)
                documents[module.Host.Identity] = module;
        }
        handled = null;
    }

    /// <summary>Says which object a document's module belongs to where that is not known yet, without beginning anew.</summary>
    internal void Know(string module, VbaObject document)
    {
        if (!attached.ContainsKey(module))
            attached[module] = new Attached(document.Type, document, null);
    }

    /// <summary>Gives programs a library where they have it not yet, without beginning anew.</summary>
    internal void Know(VbaLibrary library)
    {
        if (libraries.Exists(l => l.Library == library))
            return;
        library.Describe();
        libraries.Add((library, null));
        if (active.Count == 0)
            program = null;
    }

    /// <summary>What a program knows of the controls of a dialog: their names and kinds.</summary>
    static string ControlsOf(VbaModule module)
    {
        try
        {
            return string.Join(' ', module.Form?.All.Select(c => c.Name + ":" + (int)c.Kind) ?? []);
        }
        catch (InvalidDataException)
        {
            // A damaged dialog is found out when it is opened.
            return "";
        }
    }
}

sealed partial class Execution
{
    /// <summary>Whether a procedure of a module is among those that run.</summary>
    public bool Runs(ProgramModule module)
    {
        for (var i = 0; i < count; i++)
        {
            if (frames[i].Procedure.Module == module)
                return true;
        }
        return false;
    }
}
