namespace FreeSlate.Vba;

/// <summary>What runs the macros of a document: they see its objects there.</summary>
interface IVbaRunner
{
    ValueTask<VbaValue> RunAsync(string procedure, VbaValue[] arguments, CancellationToken cancellation);

    VbaValue Run(string procedure, VbaValue[] arguments);

    void Enable(bool allowed);
}

// The way from a document's project to a running macro.
public sealed partial class VbaProject
{
    /// <summary>What runs the macros, set by the document the project belongs to; null for a project without one.</summary>
    internal IVbaRunner? Runner { get; set; }

    VbaMachine? own;

    /// <summary>
    /// Runs a macro and gives what it gives (Empty for a Sub): <c>book.Macros!.Run("Module1.Report", 2026)</c>. The macros of a workbook see its objects as in
    /// Excel, and those of the application it is open in; a project that belongs to no document has the language alone.
    /// </summary>
    /// <param name="procedure">Its name, alone or behind its module's: "Module1.Report", "ThisWorkbook.Refresh".</param>
    /// <param name="arguments">The arguments in order. What the macro does to those it takes ByRef stands in the array afterwards.</param>
    /// <exception cref="VbaException">An error of the macro nobody handled; error 1004 or 35: there is no such macro.</exception>
    /// <exception cref="VbaCompileException">Its module has mistakes.</exception>
    /// <exception cref="InvalidOperationException">The host answers later: call <see cref="RunAsync"/>.</exception>
    public VbaValue Run(string procedure, params VbaValue[] arguments)
    {
        ArgumentNullException.ThrowIfNull(arguments);
        return Runner is { } runner ? runner.Run(procedure, arguments) : (own ??= new VbaMachine(this)).Run(procedure, arguments);
    }

    /// <summary>Runs a macro as <see cref="Run"/> does, waiting without a thread where the host answers later (a message box in a browser).</summary>
    public ValueTask<VbaValue> RunAsync(string procedure, VbaValue[]? arguments = null, CancellationToken cancellation = default) =>
        Runner is { } runner ? runner.RunAsync(procedure, arguments ?? [], cancellation) : (own ??= new VbaMachine(this)).RunAsync(procedure, arguments, cancellation);

    /// <summary>
    /// Allows the macros to run by themselves: procedures of events are called and public functions calculate in formulas. Nothing of a file runs before a
    /// program allows it, for which it asks its user, or runs one of the macros, which allows the others too.
    /// </summary>
    /// <param name="allowed">False takes the permission back.</param>
    public void Enable(bool allowed = true) => Runner?.Enable(allowed);
}
