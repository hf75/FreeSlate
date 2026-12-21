using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The host's functions by name, as given.</summary>
    Dictionary<string, (string Name, HostFunction Function)>? hostFunctions;

    /// <summary>The names of functions Excel does not have, as formulas typed into the workbook wrote them first.</summary>
    Dictionary<string, string>? spellings;

    /// <summary>
    /// Gives the formulas of the workbook a function of the host's: formulas that name it (in any case of letters)
    /// call it, where no function of Excel's has the name (a file marks a function of the host's that has the name of
    /// one of Excel's newer ones as _xludf.CONCAT). Formulas typed afterwards write the name as given here, as Excel
    /// writes the names of a macro's functions as the macro has them. A function given before under the name is
    /// replaced. The seam through which an interpreter of macros gives formulas its functions.
    /// </summary>
    /// <exception cref="ArgumentException">The name is no name a function can have.</exception>
    public void RegisterFunction(string name, HostFunction function)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(function);
        if (!FunctionName(name))
            throw new ArgumentException($"'{name}' is no name of a function.", nameof(name));
        (hostFunctions ??= new Dictionary<string, (string, HostFunction)>(StringComparer.OrdinalIgnoreCase))[name] = (name, function);
        Calculator.Register(name, Hosted(function));
        Edited();
    }

    /// <summary>
    /// Takes a function of the host's from the formulas again. Formulas that name it keep the values they have, as
    /// formulas do whose functions the engine cannot calculate (a file's cells keep the values Excel gave them); a
    /// formula without one is #NAME?.
    /// </summary>
    public bool UnregisterFunction(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (hostFunctions == null || !hostFunctions.Remove(name))
            return false;
        Calculator.Unregister(name);
        Edited();
        return true;
    }

    /// <summary>The names of the host's functions the workbook's formulas can call.</summary>
    public IReadOnlyCollection<string> RegisteredFunctions => hostFunctions == null ? [] : hostFunctions.Values.Select(f => f.Name).ToArray();

    /// <summary>
    /// How formulas typed into the workbook write the name of a function Excel does not have: a function of the host's
    /// as the host gave it, another as it was typed first (measured: FOO(1) typed after foo(1) is foo(1)).
    /// </summary>
    internal string Spelling(string name)
    {
        if (hostFunctions != null && hostFunctions.TryGetValue(name, out var hosted))
            return hosted.Name;
        spellings ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (spellings.TryGetValue(name, out var first))
            return first;
        spellings[name] = name;
        return name;
    }

    /// <summary>A host's function as the calculation calls functions: its arguments read, its result taken in.</summary>
    Call Hosted(HostFunction function) => (ref Args args) =>
    {
        var evaluator = args.E;
        var given = new FunctionArgument[args.Count];
        for (var i = 0; i < given.Length; i++)
            given[i] = FunctionArgument.Of(evaluator, args[i]);
        FunctionResult result;
        try
        {
            result = function(new FunctionCall(evaluator.Sheet, evaluator.Row, evaluator.Column, given));
        }
        catch (Exception)
        {
            // An error in a macro's function is #VALUE! in the cell, not the end of the calculation.
            return Value.BadValue;
        }
        return result.ToValue(this);
    };

    /// <summary>Letters, digits, points and underscores, beginning with a letter or an underscore.</summary>
    static bool FunctionName(string name)
    {
        if (name.Length is 0 or > 255 || !char.IsLetter(name[0]) && name[0] != '_')
            return false;
        foreach (var c in name)
        {
            if (!char.IsLetterOrDigit(c) && c is not ('.' or '_'))
                return false;
        }
        return true;
    }
}
