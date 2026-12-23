using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace FreeSlate;

// The groups functions are listed in: Excel's by number, behind them those of the workbook.
public sealed partial class Workbook
{
    /// <summary>
    /// Excel's groups by the numbers files and macros name them with (functionGroupId, Application.MacroOptions); a function of the first is listed among all alone. Measured by what
    /// Name.Category answers.
    /// </summary>
    static readonly (string Name, FunctionCategory? Category)[] excelGroups =
    [
        ("All", null), ("Financial", FunctionCategory.Financial), ("Date & Time", FunctionCategory.DateTime), ("Math & Trig", FunctionCategory.Math), ("Statistical", FunctionCategory.Statistical),
        ("Lookup & Reference", FunctionCategory.Lookup), ("Database", FunctionCategory.Database), ("Text", FunctionCategory.Text), ("Logical", FunctionCategory.Logical), ("Information", FunctionCategory.Information),
        ("Commands", null), ("Customizing", null), ("Macro Control", null), ("DDE/External", null), ("User Defined", FunctionCategory.Host), ("Engineering", FunctionCategory.Engineering), ("Cube", null),
        ("Compatibility", FunctionCategory.Compatibility), ("Web", FunctionCategory.Web), ("Azure Machine Learning", null),
    ];

    /// <summary>The names of the workbook's own groups of functions, in the order the file has them. Excel shows them, but writes none (measured: it saves their functions among the user's).</summary>
    public IReadOnlyList<string> FunctionGroups =>
        GroupList?.Elements().Where(e => e.Name.LocalName == "functionGroup").Take(byte.MaxValue).Select(g => (string?)g.Attribute("name") ?? "").ToList() ?? [];

    XElement? GroupList => markup.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "functionGroups");

    /// <summary>
    /// The group a function of a macro sheet is listed in, by its English name: Excel's groups by their numbers, then those of the workbook from the one behind as many as the file says there are of
    /// Excel's, which is 16 where it says nothing (measured: 17 is Compatibility where it says 17). Without a list of groups in the file every number is "All" (measured).
    /// </summary>
    internal string FunctionGroup(uint number)
    {
        if (GroupList is not { } groups)
            return excelGroups[0].Name;
        var count = uint.TryParse((string?)groups.Attribute("builtInGroupCount"), NumberStyles.None, CultureInfo.InvariantCulture, out var told) ? told : 16;
        if (number <= count)
            return number < excelGroups.Length ? excelGroups[number].Name : excelGroups[0].Name;
        return FunctionGroups is var own && number - count - 1 < own.Count ? own[(int)(number - count - 1)] : excelGroups[0].Name;
    }

    /// <summary>What a function the application gave is listed as: one of Excel's groups by its English name, or one of the application's own.</summary>
    static (FunctionCategory Category, string? Group) Listed(string? group) =>
        string.IsNullOrEmpty(group) ? (FunctionCategory.Host, null)
        : Array.Find(excelGroups, g => g.Name.Equals(group, StringComparison.OrdinalIgnoreCase)).Category is { } category ? (category, null) : (FunctionCategory.Host, group);
}
