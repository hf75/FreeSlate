namespace FreeSlate.Mashup.Syntax;

/// <summary>How formulas write names: as they are, or in quotes where they are no plain words (#"Changed Type").</summary>
public static class MashupNames
{
    /// <summary>A name as an expression writes it.</summary>
    public static string Text(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return IsPlain(name) ? name : Quoted(name);
    }

    /// <summary>A name as it stands between the brackets of a record or a selection, where words may be separated by blanks.</summary>
    public static string FieldText(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return IsFieldName(name) ? name : Quoted(name);
    }

    static string Quoted(string name) => "#" + MWriter.TextText(name);

    /// <summary>Whether a name needs no quotes in an expression: letters, digits and dots, and no word of the language.</summary>
    internal static bool IsPlain(string name)
    {
        if (name.Length == 0 || MashupLexer.IsKeyword(name))
            return false;
        var lexer = new MashupLexer(name);
        try
        {
            lexer.Read();
        }
        catch (MashupSyntaxException)
        {
            return false;
        }
        return lexer.Kind == Token.Name && !lexer.Quoted && lexer.Start == 0 && lexer.End == name.Length;
    }

    internal static bool IsFieldName(string name)
    {
        if (name.Length == 0 || name[0] is ' ' or '#')
            return false;
        var lexer = new MashupLexer(name);
        try
        {
            return lexer.ReadFieldName() && !lexer.Quoted && lexer.Start == 0 && lexer.End == name.Length;
        }
        catch (MashupSyntaxException)
        {
            return false;
        }
    }
}
