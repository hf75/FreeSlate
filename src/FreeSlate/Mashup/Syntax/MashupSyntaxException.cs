namespace FreeSlate.Mashup.Syntax;

/// <summary>A place in a text that is not as the language has it, and what is wrong there.</summary>
public readonly record struct MashupSyntaxError(int Start, int End, string Message);

/// <summary>Says that a text is no formula in M: where it stops being one, and why.</summary>
public sealed class MashupSyntaxException : FormatException
{
    internal MashupSyntaxException(string text, IReadOnlyList<MashupSyntaxError> errors)
        : base(Said(text, errors[0]))
    {
        Text = text;
        Errors = errors;
    }

    internal MashupSyntaxException(string text, int start, int end, string message)
        : this(text, [new MashupSyntaxError(start, end, message)])
    {
    }

    /// <summary>The text that was read.</summary>
    public string Text { get; }

    /// <summary>All that is wrong, in the order of the text: the first place that cannot be read, or every name that means nothing.</summary>
    public IReadOnlyList<MashupSyntaxError> Errors { get; }

    /// <summary>The line of a position in a text and the place in that line, both from 0.</summary>
    public static (int Line, int Column) Place(string text, int position)
    {
        ArgumentNullException.ThrowIfNull(text);
        var (line, start) = (0, 0);
        for (var i = 0; i < position && i < text.Length; i++)
        {
            if (!MashupLexer.IsNewLine(text[i]) || text[i] == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                continue;
            line++;
            start = i + 1;
        }
        return (line, position - start);
    }

    static string Said(string text, MashupSyntaxError error)
    {
        var (line, column) = Place(text, error.Start);
        return string.Create(System.Globalization.CultureInfo.InvariantCulture, $"Line {line + 1}, column {column + 1}: {error.Message}");
    }
}
