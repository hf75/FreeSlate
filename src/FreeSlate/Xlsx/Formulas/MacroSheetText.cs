namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The cells of macro sheets that give a name a value: y=5, typed without an equals sign before it. A file writes them that way with a mark of their own; the binary formats, and
/// the engine, keep the function that does it, SET.NAME("y",5) (measured).
/// </summary>
static class MacroSheetText
{
    const string Function = "SET.NAME(\"";

    /// <summary>The function a file's text y=5 stands for; the text itself where it is none.</summary>
    public static string Assigning(string text)
    {
        var sign = text.IndexOf('=');
        return sign > 0 && sign < text.Length - 1 && Name(text.AsSpan(0, sign).Trim()) ? $"{Function}{text[..sign].Trim()}\",{text[(sign + 1)..]})" : text;
    }

    /// <summary>The text a file has for the function; null where the formula has become another.</summary>
    public static string? Assigned(string formula)
    {
        if (!formula.StartsWith(Function, StringComparison.Ordinal) || !formula.EndsWith(')'))
            return null;
        var end = formula.IndexOf("\",", Function.Length, StringComparison.Ordinal);
        return end > 0 && Name(formula.AsSpan(Function.Length, end - Function.Length)) ? $"{formula[Function.Length..end]}={formula[(end + 2)..^1]}" : null;
    }

    /// <summary>Whether a text can be the name of a variable: letters, digits, dots and lines below, a letter first.</summary>
    public static bool Name(ReadOnlySpan<char> text)
    {
        if (text.Length is 0 or > 255 || !(char.IsLetter(text[0]) || text[0] is '_' or '\\'))
            return false;
        foreach (var c in text)
        {
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.' or '\\'))
                return false;
        }
        return true;
    }
}
