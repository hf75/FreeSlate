using FreeSlate.Vba;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// WorksheetFunction: the functions of worksheets as macros call them. Their names, parameters and types are those the library "Excel" declares, "_" standing for the point; the engine's calculation does the work.
/// </summary>
sealed class WorksheetFunctionObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<WorksheetFunctionObject>("WorksheetFunction", t =>
    {
        foreach (var function in SheetFunction.All)
        {
            if (function.Waits)
                t.Method(function.Signature, (o, a) => o.Excel.WorkAsync(function, a, isTyped: true));
            else
                t.Method(function.Signature, (o, a) => o.Excel.Work(function, a, isTyped: true));
        }
        t.Refused("_WSFunction, Dummy19, Dummy21", "it was never documented");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>A function of worksheets as macros know it.</summary>
sealed class SheetFunction
{
    /// <summary>The name in the library: "Norm_Dist".</summary>
    public string Name { get; }

    /// <summary>The signature for the description of WorksheetFunction: that of the library, but what has to be cells is checked by the function itself, whose errors are others.</summary>
    public string Signature { get; }

    /// <summary>Whether its answer may be a while in coming.</summary>
    public bool Waits => Name == "WebService";

    /// <summary>The function; null for one the engine does not have.</summary>
    public Function? Function { get; }

    /// <summary>Whether the argument at a place has to be cells.</summary>
    public bool TakesCells(int index) => (cells >> index & 1) != 0;

    readonly uint cells;

    /// <summary>What it gives by its declaration; Variant for what it is.</summary>
    public VbaKind Result { get; }

    /// <summary>How many arguments it has to have at least.</summary>
    public int Least { get; }

    static readonly Lazy<SheetFunction[]> all = new(Read);

    /// <summary>All of them, in the order of the library.</summary>
    public static IReadOnlyList<SheetFunction> All => all.Value;

    static SheetFunction[] Read()
    {
        ExcelLibrary.Library.Describe();
        return [.. ExcelLibrary.Library.Declared("WorksheetFunction").Where(m => (m.Kinds & VbaMemberKinds.Method) != 0 && m.Signature[0] != '_' && !m.Signature.StartsWith("Dummy", StringComparison.Ordinal)).Select(m => new SheetFunction(m.Signature))];
    }

    SheetFunction(string signature)
    {
        var end = signature.AsSpan().IndexOfAny('(', ' ');
        Name = end < 0 ? signature : signature[..end];
        // The library declares texts for these two, but takes what comes as it is (measured: Concat(1.5) is "1.5" where Trim(1.5) is "1,5").
        if (Name is "Concat" or "TextJoin")
            signature = signature.Replace(" As String,", ",", StringComparison.Ordinal);
        var close = signature.LastIndexOf(')');
        var parameters = close < 0 ? [] : signature[(Name.Length + 1)..close].Split(',', StringSplitOptions.TrimEntries);
        for (var i = 0; i < parameters.Length; i++)
        {
            if (parameters[i].Contains(" As Range", StringComparison.Ordinal))
                cells |= 1u << i;
            if (parameters[i][0] != '[')
                Least++;
        }
        Signature = signature.Replace(" As Range", "", StringComparison.Ordinal);
        Result = signature[(close + 1)..] switch { var s when s.EndsWith(" As Double", StringComparison.Ordinal) => VbaKind.Double, var s when s.EndsWith(" As String", StringComparison.Ordinal) => VbaKind.String, var s when s.EndsWith(" As Boolean", StringComparison.Ordinal) => VbaKind.Boolean, _ => VbaKind.Variant };
        Function = Functions.Find(Name == "ISO_Ceiling" ? "ISO.CEILING" : Name.Replace('_', '.'));
    }

    /// <summary>As a method of the application itself, where every argument is taken as it comes ("Application.VLookup(…)", which gives errors as values).</summary>
    public string Loose => Name + "(" + Descriptions.Numbered("Arg", 1, 30) + ")";
}
