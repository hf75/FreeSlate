using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>The host's functions by name, as given.</summary>
    Dictionary<string, (string Name, HostFunction Function, string? Group)>? hostFunctions;

    /// <summary>The names of functions Excel does not have, as formulas typed into the workbook wrote them first.</summary>
    Dictionary<string, string>? spellings;

    /// <summary>
    /// Gives the formulas of the workbook a function of the host's: formulas that name it (in any case of letters)
    /// call it, where no function of Excel's has the name (a file marks a function of the host's that has the name of
    /// one of Excel's newer ones as _xludf.CONCAT). Formulas typed afterwards write the name as given here, as Excel
    /// writes the names of a macro's functions as the macro has them. A function given before under the name is
    /// replaced. The seam through which an interpreter of macros gives formulas its functions.
    /// </summary>
    /// <param name="group">The group it is listed in (<see cref="WorksheetFunctions"/>): one of Excel's by its English name ("Financial"), or one of the application's own.</param>
    /// <exception cref="ArgumentException">The name is no name a function can have.</exception>
    public void RegisterFunction(string name, HostFunction function, string? group = null)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(function);
        if (!FunctionName(name))
            throw new ArgumentException($"'{name}' is no name of a function.", nameof(name));
        (hostFunctions ??= new Dictionary<string, (string, HostFunction, string?)>(StringComparer.OrdinalIgnoreCase))[name] = (name, function, group);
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
    /// The functions formulas of the workbook can call, in the workbook's language and by its alphabet: Excel's, and
    /// those the application registered. What an application offers its user to choose from.
    /// </summary>
    public IReadOnlyList<FunctionDescription> WorksheetFunctions =>
        hostFunctions == null ? Culture.Functions : [.. Culture.Functions.Concat(hostFunctions.Values.Select(f => Described(f.Name, f.Group))).OrderBy(f => f.Name, StringComparer.OrdinalIgnoreCase)];

    /// <summary>A function by its name in the workbook's language or in English; null for a name the workbook does not know.</summary>
    public FunctionDescription? WorksheetFunction(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        name = Functions.Plain(name);
        return Culture.Functions.Find(f => f.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? Culture.Functions.Find(f => f.EnglishName.Equals(name, StringComparison.OrdinalIgnoreCase))
               ?? (hostFunctions != null && hostFunctions.TryGetValue(name, out var hosted) ? Described(hosted.Name, hosted.Group) : null);
    }

    FunctionDescription Described(string name, string? group) => new(name, name, Listed(group).Category, true, 0, 255, false, true, [], Culture.ListSeparator) { Group = Listed(group).Group };

    /// <summary>
    /// How formulas typed into the workbook write the name of a function Excel does not have: a function of the host's
    /// as the host gave it, a macro's as its module writes it, another as it was typed first (measured: FOO(1) typed after foo(1) is foo(1)).
    /// </summary>
    internal string Spelling(string name)
    {
        if (hostFunctions != null && hostFunctions.TryGetValue(name, out var hosted))
            return hosted.Name;
        if (Calculator.Macros?.Spelled(name) is { } macro)
            return macro;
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
