using System.Globalization;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The macro an object calls as files name it and as a program sees it. Files say [0]!Go for a macro of the workbook
/// itself and [1]!Go for one of the first other workbook its formulas name; a program sees Go and 'Tools.xlsm'!Go, as
/// Excel's OnAction gives them. Which names Excel takes was measured with a list of them: any name with dots between its
/// parts (Go, Module1.Go, Sheet1.Go), one of another workbook ('Other book.xlsm'!Go), and a call with arguments between
/// apostrophes ('Go 1, 2'); it refuses a formula (=1+1), a call with parentheses, a name with a blank and one that is a
/// cell's (A1).
/// </summary>
static class MacroNames
{
    /// <summary>A macro's name in a file as a program sees it.</summary>
    public static string Read(string? text, Workbook book)
    {
        if (string.IsNullOrEmpty(text) || text[0] != '[' || text.IndexOf("]!", StringComparison.Ordinal) is not (> 0 and var end) || !int.TryParse(text.AsSpan(1, end - 1), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return text ?? "";
        var name = text[(end + 2)..];
        if (number == 0)
            return name;
        if (book.Links.Book(text[1..end])?.Address is not { Length: > 0 } address)
            return text;
        var file = Uri.UnescapeDataString(address.Split('/', '\\')[^1]);
        return "'" + file.Replace("'", "''", StringComparison.Ordinal) + "'!" + name;
    }

    /// <summary>A macro's name as a file has it, in the manner of the one it had before.</summary>
    /// <exception cref="InvalidOperationException">The name of no macro.</exception>
    public static string Write(string name, string? had, Workbook book)
    {
        name = name.Trim();
        if (name.Length == 0)
            return "";
        var own = name;
        if (name[0] == '\'' && name[^1] == '\'' && name.Length > 2)
            return name;
        if (name[0] == '\'')
        {
            // The name of another workbook may hold what its macro's cannot.
            var end = name.IndexOf("'!", 1, StringComparison.Ordinal);
            own = end > 1 ? name[(end + 2)..] : "";
        }
        else if (name.LastIndexOf('!') is > 0 and var at)
            own = name[(at + 1)..];
        if (!Valid(own))
            throw new InvalidOperationException($"'{name}' is not the name of a macro.");
        // Where the workbook has macros its own are named so.
        return own.Length == name.Length && (had?.StartsWith("[0]!", StringComparison.Ordinal) == true || string.IsNullOrEmpty(had) && book.HasProject) ? "[0]!" + name : name;
    }

    static bool Valid(string name)
    {
        if (name.Length == 0 || CellRef.TryParse(name, out _))
            return false;
        foreach (var part in name.Split('.'))
        {
            if (part.Length == 0 || !(char.IsLetter(part[0]) || part[0] == '_') || !part.All(c => char.IsLetterOrDigit(c) || c == '_'))
                return false;
        }
        return true;
    }
}
