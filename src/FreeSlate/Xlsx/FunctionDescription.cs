using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>The groups worksheet functions are listed in.</summary>
public enum FunctionCategory
{
    Financial,
    DateTime,
    Math,
    Statistical,
    Lookup,
    Database,
    Text,
    Logical,
    Information,
    Engineering,
    Web,
    /// <summary>Functions newer ones took the place of; they stay for older workbooks.</summary>
    Compatibility,
    /// <summary>The functions the application gives its workbook (<see cref="Workbook.RegisterFunction"/>).</summary>
    Host,
}

/// <summary>What an argument of a function is.</summary>
/// <param name="Name">What it is called.</param>
/// <param name="IsOptional">Whether it can be left out.</param>
/// <param name="Repeats">Whether more of its kind can follow.</param>
public readonly record struct FunctionParameter(string Name, bool IsOptional, bool Repeats);

/// <summary>A worksheet function as an application lists it for its user, in the language of the workbook.</summary>
public sealed class FunctionDescription
{
    readonly char separator;

    internal FunctionDescription(string name, string englishName, FunctionCategory category, bool isListed, int least, int most, bool isVolatile, bool isCalculated, FunctionParameter[] parameters, char separator)
    {
        (Name, EnglishName, Category, IsListed) = (name, englishName, category, isListed);
        (LeastArguments, MostArguments, IsVolatile, IsCalculated, Parameters, this.separator) = (least, most, isVolatile, isCalculated, parameters, separator);
    }

    /// <summary>The name in the workbook's language, as the user types it (SUMME).</summary>
    public string Name { get; }

    /// <summary>The name in English (SUM).</summary>
    public string EnglishName { get; }

    public FunctionCategory Category { get; }

    /// <summary>The application's own group a function of its is listed in; null for one of Excel's groups, which <see cref="Category"/> tells.</summary>
    public string? Group { get; internal init; }

    /// <summary>Whether Excel offers the function in its lists; it calculates some others where they are typed (DATEDIF).</summary>
    public bool IsListed { get; }

    public int LeastArguments { get; }
    public int MostArguments { get; }

    /// <summary>Whether the function is calculated anew with every calculation (NOW, RAND, OFFSET).</summary>
    public bool IsVolatile { get; }

    /// <summary>Whether the engine calculates the function.</summary>
    public bool IsCalculated { get; }

    /// <summary>What the arguments are; those that repeat are there once.</summary>
    public IReadOnlyList<FunctionParameter> Parameters { get; }

    /// <summary>What an argument is by its place counted from 0, one that repeats with its number (number 3); null beyond the last.</summary>
    public FunctionParameter? Parameter(int index)
    {
        if (index < 0 || index >= MostArguments || Parameters.Count == 0)
            return null;
        var first = Parameters.Count;
        while (first > 0 && Parameters[first - 1].Repeats)
            first--;
        if (index < first)
            return Parameters[index];
        var length = Parameters.Count - first;
        if (length == 0)
            return null;
        var parameter = Parameters[first + (index - first) % length];
        return parameter with { Name = $"{parameter.Name} {(index - first) / length + 1}", IsOptional = index >= LeastArguments };
    }

    /// <summary>The function with its arguments, those that can be left out in brackets: ROUND(number, digits), SUM(number 1, [number 2], …).</summary>
    public string Signature
    {
        get
        {
            var text = new StringBuilder(Name).Append('(');
            var repeating = Parameters.Count(p => p.Repeats);
            var shown = Math.Min(MostArguments, Parameters.Count + repeating);
            for (var i = 0; i < shown; i++)
            {
                if (i > 0)
                    text.Append(separator).Append(' ');
                var parameter = Parameter(i)!.Value;
                text.Append(parameter.IsOptional ? $"[{parameter.Name}]" : parameter.Name);
            }
            if (repeating > 0)
                text.Append(separator).Append(" …");
            return text.Append(')').ToString();
        }
    }

    public override string ToString() => Signature;
}
