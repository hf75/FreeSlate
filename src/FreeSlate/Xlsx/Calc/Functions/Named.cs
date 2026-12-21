using System.Collections.Concurrent;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// A function's name written alone, as a value: GROUPBY(A2:A9, B2:B9, SUM), MAP(A1:A3, ABS), LET(f, SUM, f(1, 2)).
static partial class Functions
{
    /// <summary>The functions named alone so far, as values; and for each the forms of a call with so many values.</summary>
    static readonly ConcurrentDictionary<Function, Lambda> namedAlone = new();
    static readonly ConcurrentDictionary<(Function, int), Lambda> namedCalls = new();

    /// <summary>
    /// The function a name stands for where it is written alone (files write it with the prefix _xleta.), as a value
    /// LAMBDA could have made; null where the name is no function's, LET's and LAMBDA's too, which name what they
    /// work on (measured: TYPE(LET) 16, ERROR.TYPE(LET) 5). It takes from its fewest to its most values (measured:
    /// MAP({1,2},PERCENTOF) is #VALUE!, REDUCE(0,{1,2,3},SUM) 6, TYPE(SUM) 128).
    /// </summary>
    public static Lambda? Named(string name)
    {
        if (name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase))
            name = name[7..];
        if (Find(name) is not { } function || function.Name is "LET" or "LAMBDA")
            return null;
        return namedAlone.GetOrAdd(function, static f => new Lambda(Placeholders(Math.Min(f.Most, 255)), f.Least, Called(f, 0), null, f));
    }

    /// <summary>
    /// A function named alone in the form for a call with so many values: LAMBDA(a, b, F(a, b)), so that the function
    /// is given just those (SUM given one value is not SUM given one and some left empty). Where it takes fewer or
    /// more, the function as a value, which a call refuses.
    /// </summary>
    public static Lambda Named(Function function, int count)
    {
        if (count < function.Least || count > function.Most || count > 255)
            return namedAlone.GetOrAdd(function, static f => new Lambda(Placeholders(Math.Min(f.Most, 255)), f.Least, Called(f, 0), null, f));
        return namedCalls.GetOrAdd((function, count), static key => new Lambda(Placeholders(key.Item2), key.Item2, Called(key.Item1, key.Item2), null));
    }

    /// <summary>Names for the values of a call, none of which a formula can write (a name does not begin with a digit).</summary>
    static string[] Placeholders(int count)
    {
        var names = new string[count];
        for (var i = 0; i < count; i++)
            names[i] = (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        return names;
    }

    /// <summary>The call of a function with the first so many placeholders for its arguments, bound to it (not found again by its name, which files write with a prefix).</summary>
    static FunctionNode Called(Function function, int count)
    {
        var arguments = new Node[count];
        for (var i = 0; i < count; i++)
            arguments[i] = new NameNode(null, (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
        return new FunctionNode(function.Name, arguments, "") { Bound = function };
    }
}
