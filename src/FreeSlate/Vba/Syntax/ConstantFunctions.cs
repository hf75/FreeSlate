using FreeSlate.Vba.Library;

namespace FreeSlate.Vba.Syntax;

/// <summary>The functions that may stand in an expression of conditional compilation ([MS-VBAL] 5.6.16.2); they are those of the library.</summary>
static class ConstantFunctions
{
    static readonly HashSet<string> Names = new(StringComparer.OrdinalIgnoreCase)
    {
        "Int", "Fix", "Abs", "Sgn", "Len", "LenB", "CBool", "CByte", "CCur", "CDate", "CDbl", "CInt", "CLng", "CLngLng", "CLngPtr", "CSng", "CStr", "CVar",
    };

    public static bool Has(string name) => Names.Contains(name);

    public static VbaValue Call(string name, VbaValue argument) => VbaStandard.Library.FindFunction(name)!.Call(null, null, VbaMemberKinds.Method, [argument]);
}
