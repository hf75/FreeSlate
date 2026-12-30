using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// References to cells of a sheet that is gone. Excel goes on showing the cells (=#REF!A1+1) and keeps them in its binary files; in its other files it writes #REF!
/// alone, and it opens none that says more (measured).
/// </summary>
static class LostSheets
{
    /// <summary>The elements of a workbook's parts that hold formulas.</summary>
    static readonly HashSet<string> Formulas = new(StringComparer.Ordinal)
    {
        "f", "definedName", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula", "oldFormula",
    };

    const string Mark = "#REF!";

    /// <summary>Puts in what is saved of a workbook as it has to be said, also of the parts its package holds already.</summary>
    public static Dictionary<string, byte[]?> Bare(IReadOnlyDictionary<string, byte[]> held, Dictionary<string, byte[]?> saved)
    {
        foreach (var (name, bytes) in held)
        {
            if (!saved.ContainsKey(name) && Bare(bytes) is { } bare)
                saved[name] = bare;
        }
        foreach (var (name, bytes) in saved.ToList())
        {
            if (bytes != null && Bare(bytes) is { } bare)
                saved[name] = bare;
        }
        return saved;
    }

    /// <summary>A part whose formulas name no cells of lost sheets; null where it is that already.</summary>
    public static byte[]? Bare(ReadOnlySpan<byte> part)
    {
        if (!Holds(part))
            return null;
        var text = Encoding.UTF8.GetString(part);
        var result = new StringBuilder(text.Length);
        var (done, changed) = (0, false);
        for (var at = text.IndexOf(Mark, StringComparison.Ordinal); at >= 0; at = text.IndexOf(Mark, at + 1, StringComparison.Ordinal))
        {
            var from = at + Mark.Length;
            var end = Cells(text, from);
            if (end == from || !InFormula(text, at))
                continue;
            result.Append(text, done, from - done);
            (done, changed) = (end, true);
        }
        return changed ? Encoding.UTF8.GetBytes(result.Append(text, done, text.Length - done).ToString()) : null;
    }

    static bool Holds(ReadOnlySpan<byte> part)
    {
        for (var at = part.IndexOf("#REF!"u8); at >= 0;)
        {
            part = part[(at + Mark.Length)..];
            if (part.Length > 0 && (char.IsAsciiLetterOrDigit((char)part[0]) || part[0] == '$'))
                return true;
            at = part.IndexOf("#REF!"u8);
        }
        return false;
    }

    /// <summary>Where the cells end that begin here: A1, $A$1:$B$2, A:B; what follows a colon alone (#REF!:B2) stays.</summary>
    static int Cells(string text, int at)
    {
        var end = Part(at);
        if (end == at)
            return at;
        while (end < text.Length && text[end] == ':' && Part(end + 1) is var next && next > end + 1 && (next == text.Length || text[next] is not ('(' or '!')))
            end = next;
        return end;

        int Part(int i)
        {
            while (i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] is '$' or '_' or '.'))
                i++;
            return i;
        }
    }

    /// <summary>Whether a place lies in the text of an element that holds a formula, and in no text constant of that.</summary>
    static bool InFormula(string text, int at)
    {
        var close = text.LastIndexOf('>', at);
        var open = close < 0 ? -1 : text.LastIndexOf('<', close);
        if (open < 0 || text.LastIndexOf('<', at) != open)
            return false;
        var end = text.AsSpan(open + 1, close - open - 1).IndexOfAny(" \t\r\n/");
        var name = end < 0 ? text[(open + 1)..close] : text.Substring(open + 1, end);
        if (!Formulas.Contains(name[(name.IndexOf(':') + 1)..]))
            return false;
        var said = text[(close + 1)..at].Replace("&quot;", "\"", StringComparison.Ordinal);
        return said.Count(c => c == '"') % 2 == 0;
    }
}
