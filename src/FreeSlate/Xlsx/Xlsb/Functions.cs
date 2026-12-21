namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The built-in functions of formulas by their numbers ([MS-XLSB] 2.5.98.10 Ftab for the worksheet functions,
/// 2.5.98.5 Cetab for the commands of macro sheets): name, least and most arguments. Number 255 calls a function
/// given by name in front of its arguments: one of a newer Excel (_xlfn.), of an add-in, of VBA.
/// </summary>
static partial class Functions
{
    /// <summary>The number of the call by name.</summary>
    public const int ByName = 0xFF;

    public static string? Name(int number, bool command)
    {
        var names = command ? CommandNames : WorksheetNames;
        return number >= 0 && number < names.Length ? names[number] : null;
    }

    /// <summary>The least and the most arguments a function takes.</summary>
    public static (int Least, int Most) Arguments(int number, bool command)
    {
        var counts = command ? CommandCounts : WorksheetCounts;
        if (number < 0 || number >= counts.Length)
            return (0, 255);
        return (counts[number] >> 8, counts[number] & 0xFF);
    }

    static Dictionary<string, int>? worksheetNumbers, commandNumbers;

    /// <summary>The number of a built-in function by its name, ignoring case; -1 where it has none.</summary>
    public static int Number(string name, bool command)
    {
        var numbers = command ? commandNumbers ??= Index(CommandNames) : worksheetNumbers ??= Index(WorksheetNames);
        return numbers.TryGetValue(name, out var number) ? number : -1;
    }

    static Dictionary<string, int> Index(string?[] names)
    {
        var index = new Dictionary<string, int>(names.Length, StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < names.Length; i++)
            if (names[i] is { } name)
                index.TryAdd(name, i);
        return index;
    }
}
