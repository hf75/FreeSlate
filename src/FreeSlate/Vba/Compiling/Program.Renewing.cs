using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Compiling;

// A project whose modules a program of its own changes while it runs: a macro that writes macros.
sealed partial class Program
{
    /// <summary>
    /// Takes over what the project has become: modules that are new join the program, others go, and one whose text changed is read again, its variables as at the beginning. What
    /// runs goes on as it is: a module of which something runs keeps its old code until the last run has ended. Code compiled already keeps to the procedures it found.
    /// </summary>
    /// <param name="libraries">The libraries the project has now.</param>
    /// <param name="stays">Whether something of a module runs.</param>
    /// <param name="differs">Whether a module with the same text is another all the same: the controls of a dialog are part of its class.</param>
    /// <param name="attach">Says what stands behind a module before its names are looked up.</param>
    /// <returns>Whether anything changed.</returns>
    public bool Renew(IReadOnlyList<VbaLibrary> libraries, Func<ProgramModule, bool> stays, Func<VbaModule, bool> differs, Action<ProgramModule> attach)
    {
        var before = Modules.ToDictionary(m => m.Source);
        var (all, fresh) = (new List<ProgramModule>(), new List<ProgramModule>());
        foreach (var source in Project.Modules)
        {
            if (before.Remove(source, out var there) && (there.IsCurrent && !differs(source) || stays(there)))
            {
                all.Add(there);
                continue;
            }
            var module = new ProgramModule(this, source, VbaParser.Read(source.Name, source.Code, Project.Constants, source.Kind == VbaModuleKind.Standard));
            attach(module);
            all.Add(module);
            fresh.Add(module);
        }
        if (fresh.Count == 0 && before.Count == 0)
            return false;
        Libraries = libraries;
        Modules.Clear();
        Modules.AddRange(all);
        byName.Clear();
        foreach (var module in all)
            byName.TryAdd(module.Source.Name, module);
        foreach (var module in fresh)
            module.Declare();
        // Whether objects are counted stays as it was: those made before were not.
        foreach (var module in fresh)
            module.Bind();
        foreach (var module in fresh)
            BindEvents(module);
        return true;
    }
}
