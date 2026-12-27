using System.Runtime.ExceptionServices;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// How macros run: a machine for the project of each workbook, all of which see the same application.
public sealed partial class ExcelApplication
{
    /// <summary>
    /// Allows the macros of a workbook to run by themselves (see <see cref="VbaProject.Enable"/>).
    /// </summary>
    /// <param name="book">The workbook, which is open in the application.</param>
    /// <param name="allowed">False takes the permission back.</param>
    public void EnableMacros(Workbook book, bool allowed = true)
    {
        Allow(Find(book), allowed);
    }

    void Allow(Opened known, bool allowed)
    {
        // A workbook made here may run macros before it has any: what runs them is made with the first ones it gets.
        if (known.AllowsMacros == allowed && (!allowed || known.Machine?.Project == known.Book.Macros))
            return;
        known.AllowsMacros = allowed;
        if (allowed)
            MachineOf(known);
        FunctionsChanged();
    }

    /// <summary>Whether the macros of a workbook may run by themselves.</summary>
    public bool AllowsMacros(Workbook book) => Find(book).AllowsMacros;

    /// <summary>
    /// What runs the macros of a workbook: to debug them, to call procedures of its classes; null for a workbook without macros.
    /// </summary>
    public VbaMachine? Machine(Workbook book) => MachineOf(Find(book));

    /// <summary>A program knows the library of projects (VBIDE) where it refers to it.</summary>
    static void KnowProjects(VbaMachine machine)
    {
        if (machine.Project.References.Any(r => r.Name.Equals("VBIDE", StringComparison.OrdinalIgnoreCase)))
            machine.Know(ProjectLibrary.Library);
    }

    VbaMachine? MachineOf(Opened known)
    {
        if (known.Book.Macros is not { } project)
            return known.Machine = null;
        VbaMachine machine;
        if (known.Machine is { } there && there.Project == project)
        {
            // Somebody changed the text of a module: it is read again, once nothing of it runs any more.
            if (there.IsRunning || there.IsCurrent)
            {
                KnowControls(there, known.Book);
                return there;
            }
            there.Reset();
            knownControls.Remove(there);
            machine = there;
        }
        else
        {
            machine = new VbaMachine(project, machineHost, known.Book.Culture);
            machine.Add(ExcelLibrary.Library, Global);
            machine.Add(OfficeLibrary.Library);
        }
        machine.Fonts = known.Book.Fonts;
        KnowProjects(machine);
        if (known.Book.CodeName is { } name && project[name] != null)
            machine.Attach(name, new WorkbookObject(known.Book));
        foreach (var sheet in known.Book.Sheets)
        {
            if (sheet.CodeName is { } code && project[code] != null)
                machine.Attach(code, ObjectOf(sheet));
        }
        AddForms(machine, known.Book);
        return known.Machine = machine;
    }

    /// <summary>Gives a machine the library of forms and what stands behind the project's forms, by whoever describes them.</summary>
    static partial void AddForms(VbaMachine machine, Workbook book);

    /// <summary>The workbook whose project a machine runs: what macros know as ThisWorkbook.</summary>
    internal Workbook? BookOf(VbaMachine? machine) => machine == null ? null : opened.Find(o => o.Machine == machine)?.Book;

    /// <summary>
    /// Runs a macro of a workbook that is open: "Module1.Report" of the workbook in front, "Tools.xlsm!Report" or "'My tools.xlsm'!Module1.Report" of another.
    /// </summary>
    /// <param name="macro">The macro.</param>
    /// <param name="arguments">Its arguments in order. What it does to those it takes ByRef stands in the array afterwards.</param>
    /// <param name="cancellation">Stops the macro.</param>
    /// <exception cref="VbaException">An error of the macro nobody handled; error 1004: there is no such macro.</exception>
    /// <exception cref="VbaCompileException">Its module has mistakes.</exception>
    public ValueTask<VbaValue> RunAsync(string macro, VbaValue[]? arguments = null, CancellationToken cancellation = default)
    {
        ArgumentNullException.ThrowIfNull(macro);
        if (MacroSheetOf(macro, null) is { } own)
            return RunSheetAsync(own.Book, own.Start, macro, arguments ?? [], cancellation, enables: true);
        var (book, procedure) = MacroOf(macro, null);
        return RunAsync(book, procedure, arguments ?? [], cancellation, enables: true);
    }

    /// <summary>The workbook and the procedure a macro's name means.</summary>
    /// <param name="macro">The name as macros write it.</param>
    /// <param name="from">The workbook of the macro that calls it; null for the user.</param>
    (Workbook Book, string Procedure) MacroOf(string macro, Workbook? from)
    {
        ArgumentNullException.ThrowIfNull(macro);
        var mark = macro.LastIndexOf('!');
        if (mark >= 0)
        {
            var name = macro[..mark].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
            var book = name == "[0]" ? from ?? active : opened.Find(o => string.Equals(NameOf(o.Book), name, StringComparison.OrdinalIgnoreCase))?.Book;
            return book != null ? (book, macro[(mark + 1)..]) : throw NoMacro(macro);
        }
        return (from ?? active ?? throw NoMacro(macro), macro);
    }

    static VbaException NoMacro(string macro) =>
        ExcelErrors.Failed($"Cannot run the macro '{macro}'. The macro may not be available in this workbook or all macros may be disabled.");

    async ValueTask<VbaValue> RunAsync(Workbook book, string procedure, VbaValue[] arguments, CancellationToken cancellation, bool enables = false)
    {
        var machine = Ready(book, procedure, enables);
        var guard = machine.Guard;
        Begin(procedure);
        try
        {
            // What a function of a formula runs may change nothing either.
            machine.Guard = calling != null ? FormulaGuard.Instance : null;
            if (cancellation.CanBeCanceled)
                stops = cancellation;
            return await machine.RunAsync(procedure, arguments, cancellation);
        }
        catch (RunFailed failed) when (running == 1)
        {
            ExceptionDispatchInfo.Throw(failed.InnerException!);
            throw;
        }
        finally
        {
            machine.Guard = guard;
            Ended();
            if (IsQuitting && running == 0)
                await LeaveAsync();
        }
    }

    VbaValue Run(Workbook book, string procedure, VbaValue[] arguments)
    {
        var machine = Ready(book, procedure, enables: true);
        var guard = machine.Guard;
        Begin(procedure);
        try
        {
            machine.Guard = calling != null ? FormulaGuard.Instance : null;
            return machine.Run(procedure, arguments);
        }
        catch (RunFailed failed) when (running == 1)
        {
            ExceptionDispatchInfo.Throw(failed.InnerException!);
            throw;
        }
        finally
        {
            machine.Guard = guard;
            Ended();
            // Where the host answers later, the rest of it goes on by itself.
            if (IsQuitting && running == 0)
                _ = LeaveAsync().AsTask();
        }
    }

    /// <summary>The machine that runs a macro of a workbook, which has to have it.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="procedure">The macro.</param>
    /// <param name="enables">Whether the program itself runs it, which lets the workbook's macros run from then on. Another macro, a time or a button does not: the macros have to be allowed.</param>
    VbaMachine Ready(Workbook book, string procedure, bool enables)
    {
        var known = Find(book);
        if (!enables && !known.AllowsMacros || MachineOf(known) is not { } machine || !machine.HasProcedure(procedure))
            throw NoMacro(procedure);
        Allow(known, true);
        return machine;
    }

    /// <summary>How many runs stand in each other.</summary>
    int running;

    /// <summary>Whether a macro runs.</summary>
    public bool IsRunning => running > 0;

    bool alerted, updated;

    /// <summary>Keeps what the first run finds of the settings that are as before after it (both measured).</summary>
    void KeepSettings() => (alerted, updated) = (DisplayAlerts, ScreenUpdating);

    /// <summary>
    /// A run begins. The first of them is a step of its own for the program that keeps steps (<see cref="Workbook.History"/>): it can take back what a macro did, which Excel cannot.
    /// </summary>
    void Begin(string procedure)
    {
        if (running++ > 0 || calling != null)
            return;
        KeepSettings();
        foreach (var known in opened)
            known.Book.History.Part(procedure);
    }

    /// <summary>A run has ended. After the last of them what was put off is calculated, the screen shows it, and Excel asks its questions again.</summary>
    void Ended()
    {
        if (--running > 0 || calling != null)
            return;
        KeepControls();
        UnseenModels.Clear();
        clipping?.Leave();
        foreach (var known in opened.ToArray())
            Settle(known.Book);
        ScreenUpdating = updated;
        DisplayAlerts |= alerted;
        KeptOf(Object.KeptBy).Remove("StatusBar");
    }

    /// <summary>What the project of a workbook calls to run its macros.</summary>
    internal sealed class Runner(Workbook book) : IVbaRunner
    {
        public ValueTask<VbaValue> RunAsync(string procedure, VbaValue[] arguments, CancellationToken cancellation) => Of(book).RunAsync(book, procedure, arguments, cancellation, enables: true);

        public VbaValue Run(string procedure, VbaValue[] arguments) => Of(book).Run(book, procedure, arguments);

        public void Enable(bool allowed) => Of(book).EnableMacros(book, allowed);
    }
}
