using System.Text;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// The text of a module as the file keeps it: the code, and in between lines the editor does not show, which say what the module is
/// (Attribute VB_PredeclaredId = True) and what the project knows of its procedures and variables (Attribute Total.VB_Description = "…",
/// below the line that declares it).
/// </summary>
static class VbaSource
{
    /// <summary>A line the editor does not show.</summary>
    /// <param name="Member">The procedure or variable it is about; empty for the module.</param>
    /// <param name="Accessor">For one below a property's procedure which it stands below: "Get", "Let" or "Set".</param>
    /// <param name="Name">What it says ("VB_Description").</param>
    /// <param name="Value">The value as it stands there, a text in quotation marks.</param>
    public readonly record struct Hidden(string Member, string Accessor, string Name, string Value)
    {
        public override string ToString() => Member.Length > 0 ? $"Attribute {Member}.{Name} = {Value}\r\n" : $"Attribute {Name} = {Value}\r\n";
    }

    /// <summary>Something a module declares that the project can say something of.</summary>
    /// <param name="Name">Its name.</param>
    /// <param name="Accessor">For a property's procedure which it is: "Get", "Let" or "Set".</param>
    /// <param name="IsVariable">Whether it is a variable or constant of the module.</param>
    public readonly record struct Declaration(string Name, string Accessor = "", bool IsVariable = false);

    /// <summary>Takes a module's text apart.</summary>
    public static (List<Hidden> Hidden, string Code) Split(string text)
    {
        var hidden = new List<Hidden>();
        var code = new StringBuilder(text.Length);
        var (continued, accessor) = (false, "");
        for (var at = 0; at < text.Length;)
        {
            var end = LineEnd(text, at);
            var line = text.AsSpan(at, end - at);
            at = end;
            if (!continued && Parse(line) is { } found)
            {
                hidden.Add(found.Member.Length > 0 ? found with { Accessor = accessor } : found);
                continue;
            }
            code.Append(line);
            if (!continued)
            {
                var (declared, inside) = (new List<Declaration>(), false);
                Declared(line, declared, ref inside);
                accessor = declared is [var one] ? one.Accessor : "";
            }
            continued = Continues(line);
        }
        return (hidden, code.ToString());
    }

    /// <summary>
    /// A module's code with the hidden lines of its procedures and variables below their declarations, every line ended as the file
    /// ends them. What is said of something the code declares no more is left out, as the editor forgets it with the declaration.
    /// </summary>
    public static string Join(string code, IReadOnlyCollection<Hidden> hidden)
    {
        var lines = Whole(code);
        var output = new StringBuilder(code.Length + 64 * hidden.Count);
        var (declared, inside) = (new List<Declaration>[lines.Count], false);
        for (var i = 0; i < lines.Count; i++)
            Declared(lines[i], declared[i] = [], ref inside);
        var there = declared.SelectMany(d => d).ToList();
        var left = hidden.ToList();
        for (var i = 0; i < lines.Count; i++)
        {
            output.Append(lines[i]);
            foreach (var (name, accessor, _) in declared[i])
            {
                // What stood below a property's procedure that is gone goes to the first there is.
                foreach (var line in left.Where(h => Same(h.Member, name) && (Same(h.Accessor, accessor) || !there.Any(t => Same(t.Name, name) && Same(t.Accessor, h.Accessor)))).ToList())
                {
                    output.Append(line with { Member = name });
                    left.Remove(line);
                }
            }
        }
        return output.ToString();
    }

    /// <summary>The procedures, and the variables outside of them, that the code declares.</summary>
    public static List<Declaration> Declared(string code)
    {
        var (declared, inside) = (new List<Declaration>(), false);
        foreach (var line in Whole(code))
            Declared(line, declared, ref inside);
        return declared;
    }

    /// <summary>The lines of the code, those that go on in the next as one, each with its end as the file writes it.</summary>
    static List<string> Whole(string code)
    {
        var lines = new List<string>();
        var line = new StringBuilder();
        for (var at = 0; at < code.Length;)
        {
            var end = LineEnd(code, at);
            var part = code.AsSpan(at, end - at).TrimEnd("\r\n");
            line.Append(part).Append("\r\n");
            if (!Continues(part) || end == code.Length)
            {
                lines.Add(line.ToString());
                line.Clear();
            }
            at = end;
        }
        return lines;
    }

    /// <summary>Where the line after the one at a place begins.</summary>
    static int LineEnd(string text, int at)
    {
        var end = text.AsSpan(at).IndexOfAny('\r', '\n');
        if (end < 0)
            return text.Length;
        end += at;
        return end + (text[end] == '\r' && end + 1 < text.Length && text[end + 1] == '\n' ? 2 : 1);
    }

    /// <summary>Whether a line goes on in the next: it ends with a space and an underscore, comments too.</summary>
    static bool Continues(ReadOnlySpan<char> line)
    {
        line = line.TrimEnd();
        return line.Length > 1 && line[^1] == '_' && char.IsWhiteSpace(line[^2]);
    }

    static Hidden? Parse(ReadOnlySpan<char> line)
    {
        const string Word = "Attribute";
        line = line.Trim();
        if (!line.StartsWith(Word, StringComparison.OrdinalIgnoreCase) || line.Length == Word.Length || !char.IsWhiteSpace(line[Word.Length]))
            return null;
        line = line[Word.Length..];
        var equals = line.IndexOf('=');
        if (equals < 0)
            return null;
        var name = line[..equals].Trim();
        var value = line[(equals + 1)..].Trim();
        if (name.Length == 0 || value.Length == 0)
            return null;
        // The name of a member may stand in brackets, which then may hold a point.
        var from = name[0] == '[' && name.IndexOf(']') is > 0 and var close ? close : 0;
        var point = name[from..].IndexOf('.');
        return point < 0 ? new Hidden("", "", name.ToString(), value.ToString()) : new Hidden(name[..(from + point)].ToString(), "", name[(from + point + 1)..].ToString(), value.ToString());
    }

    /// <summary>What a line of code declares that the project can say something of.</summary>
    /// <param name="line">The line, with those it goes on in.</param>
    /// <param name="declared">Takes what it declares.</param>
    /// <param name="inside">Whether the line stands in a procedure, whose variables are its own.</param>
    static void Declared(ReadOnlySpan<char> line, List<Declaration> declared, ref bool inside)
    {
        var at = 0;
        var word = Next(line, ref at);
        if (Same(word, "End"))
        {
            if (Next(line, ref at) is { } what && (Same(what, "Sub") || Same(what, "Function") || Same(what, "Property")))
                inside = false;
            return;
        }
        var variables = false;
        for (; Same(word, "Public") || Same(word, "Private") || Same(word, "Friend") || Same(word, "Global") || Same(word, "Static") || Same(word, "Dim"); word = Next(line, ref at))
            variables = true;
        if (Same(word, "Declare"))
        {
            word = Next(line, ref at);
            if (Same(word, "PtrSafe"))
                word = Next(line, ref at);
            if (Same(word, "Sub") || Same(word, "Function"))
                Add(Next(line, ref at));
            return;
        }
        if (Same(word, "Sub") || Same(word, "Function"))
        {
            Add(Next(line, ref at));
            inside = true;
            return;
        }
        if (Same(word, "Property"))
        {
            var accessor = Next(line, ref at);
            Add(Next(line, ref at), Same(accessor, "Get") ? "Get" : Same(accessor, "Let") ? "Let" : "Set");
            inside = true;
            return;
        }
        if (Same(word, "Event"))
        {
            Add(Next(line, ref at));
            return;
        }
        if (inside || !variables && !Same(word, "Const") || Same(word, "Enum") || Same(word, "Type"))
            return;
        if (Same(word, "Const"))
            word = Next(line, ref at);
        while (word.Length > 0)
        {
            if (Same(word, "WithEvents"))
                word = Next(line, ref at);
            Add(word, variable: true);
            // On to the next after a comma that stands neither in brackets nor in a text.
            var (depth, quoted, more) = (0, false, false);
            for (; at < line.Length && !more; at++)
            {
                switch (line[at])
                {
                    case '"': quoted = !quoted; break;
                    case '\'' when !quoted: return;
                    case '(' when !quoted: depth++; break;
                    case ')' when !quoted: depth--; break;
                    case ',' when !quoted && depth <= 0: more = true; break;
                }
            }
            word = more ? Next(line, ref at) : "";
        }

        void Add(string name, string accessor = "", bool variable = false)
        {
            if (name.Length > 0)
                declared.Add(new Declaration(name, accessor, variable));
        }
    }

    /// <summary>The next word of a line; empty where something else stands there.</summary>
    static string Next(ReadOnlySpan<char> line, ref int at)
    {
        while (at < line.Length && (char.IsWhiteSpace(line[at]) || line[at] == '_' && (at + 1 == line.Length || char.IsWhiteSpace(line[at + 1]))))
            at++;
        var start = at;
        if (at < line.Length && line[at] == '[')
        {
            var close = line[at..].IndexOf(']');
            at = close < 0 ? line.Length : at + close + 1;
        }
        else
        {
            while (at < line.Length && (char.IsLetterOrDigit(line[at]) || line[at] == '_'))
                at++;
        }
        return line[start..at].ToString();
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    /// <summary>A text as source code writes it.</summary>
    public static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"") + "\"";

    /// <summary>
    /// A description as source code writes it: with the ends of its lines, and "\" itself, told by letters (measured: "one\r\ntwo", "C:\\temp",
    /// "say ""yes"""; a tab stays one).
    /// </summary>
    public static string Told(string text) => Quoted(text.Replace(@"\", @"\\").Replace("\r", @"\r").Replace("\n", @"\n"));

    /// <summary>The description such a value tells.</summary>
    public static string Untold(string value)
    {
        var text = Unquoted(value);
        if (!text.Contains('\\'))
            return text;
        var output = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            var sign = text[i] == '\\' && i + 1 < text.Length ? text[i + 1] switch { 'r' => '\r', 'n' => '\n', '\\' => '\\', _ => '\0' } : '\0';
            output.Append(sign == '\0' ? text[i] : sign);
            if (sign != '\0')
                i++;
        }
        return output.ToString();
    }

    /// <summary>The text of a value in quotation marks, another value as it is.</summary>
    public static string Unquoted(string value) => value.Length > 1 && value[0] == '"' && value[^1] == '"' ? value[1..^1].Replace("\"\"", "\"") : value;
}
