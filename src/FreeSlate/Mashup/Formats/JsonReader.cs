using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// Reads JSON as Excel does (<c>Json.Document</c>). It is less strict than the format: a comma may stand behind the last
/// item, a name may do without quotes, and a text may hold the end of a line. What it does not take is an error with the
/// character and its place; one that lacks its end says neither, nor does one with the character 0, which is an end too.
/// </summary>
ref struct JsonReader
{
    readonly string text;
    readonly CancellationToken cancel;
    int at;

    JsonReader(string text, CancellationToken cancel) => (this.text, this.cancel) = (text, cancel);

    public static MValue Read(string text, CancellationToken cancel)
    {
        var reader = new JsonReader(text, cancel);
        reader.SkipBlanks();
        var value = reader.Value();
        reader.SkipBlanks();
        return reader.at == text.Length ? value : throw reader.Wrong();
    }

    /// <summary>The error about the character that stands here, or about the end of the text.</summary>
    readonly MException Wrong() => at >= text.Length || text[at] == '\0' ? MException.Format("The JSON ends too early.") : Wrong(text[at].ToString());

    readonly MException Wrong(string piece) =>
        MException.Format("The JSON has a character that cannot stand there.", new MRecord(("Value", MText.Of(piece)), ("Position", MNumber.Of(at))));

    void SkipBlanks()
    {
        while (at < text.Length && char.IsWhiteSpace(text[at]))
            at++;
    }

    MValue Value()
    {
        if (DeepStack.IsLow)
            return Deeper();
        if (at >= text.Length)
            throw Wrong();
        switch (text[at])
        {
            case '{':
                return Record();
            case '[':
                return List();
            case '"':
                return MText.Of(Text());
            case 't':
                return Word("true", MLogical.True);
            case 'f':
                return Word("false", MLogical.False);
            case 'n':
                return Word("null", MNull.Value);
            case '-' or (>= '0' and <= '9'):
                return Number();
            default:
                throw Wrong();
        }
    }

    /// <summary>Goes on with another stack where this one runs out.</summary>
    MValue Deeper()
    {
        var (source, from, token) = (text, at, cancel);
        var (value, end) = DeepStack.Go(() =>
        {
            var reader = new JsonReader(source, token) { at = from };
            return (reader.Value(), reader.at);
        }, () => MException.Format("The JSON is nested too deeply."));
        at = end;
        return value;
    }

    MValue Word(string word, MValue value)
    {
        foreach (var c in word)
        {
            if (at >= text.Length || text[at] != c)
                throw Wrong();
            at++;
        }
        return value;
    }

    MRecord Record()
    {
        var names = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var values = new List<MReference>();
        for (at++; ;)
        {
            SkipBlanks();
            if (at < text.Length && text[at] == '}')
                break;
            var name = Name();
            if (!seen.Add(name))
                throw MException.Format("A name comes twice in one object.");
            names.Add(name);
            SkipBlanks();
            if (at >= text.Length || text[at] != ':')
                throw Wrong();
            at++;
            SkipBlanks();
            values.Add(Value());
            if (!Goes('}'))
                break;
        }
        at++;
        return new MRecord(MKeys.Unique([.. names]), [.. values]);
    }

    MList List()
    {
        var values = new List<MReference>();
        for (at++; ;)
        {
            SkipBlanks();
            if (at < text.Length && text[at] == ']')
                break;
            values.Add(Value());
            if (!Goes(']'))
                break;
        }
        at++;
        return MList.Of([.. values]);
    }

    /// <summary>Behind an item: whether there may be more.</summary>
    bool Goes(char end)
    {
        cancel.ThrowIfCancellationRequested();
        SkipBlanks();
        if (at < text.Length && text[at] == end)
            return false;
        if (at >= text.Length || text[at] != ',')
            throw Wrong();
        at++;
        return true;
    }

    string Name()
    {
        if (at < text.Length && text[at] == '"')
            return Text();
        var start = at;
        while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '$'))
            at++;
        return at > start ? text[start..at] : throw Wrong();
    }

    string Text()
    {
        var start = ++at;
        var end = text.AsSpan(at).IndexOfAny('"', '\\');
        if (end >= 0 && text[at + end] == '"')
        {
            at += end + 1;
            return text[start..(at - 1)];
        }
        var written = new StringBuilder();
        while (true)
        {
            if (at >= text.Length)
                throw Wrong();
            var c = text[at];
            if (c == '"')
            {
                at++;
                return written.ToString();
            }
            if (c != '\\')
            {
                written.Append(c);
                at++;
                continue;
            }
            if (++at >= text.Length)
                throw Wrong();
            switch (text[at])
            {
                case '"' or '\\' or '/':
                    written.Append(text[at]);
                    break;
                case 'b':
                    written.Append('\b');
                    break;
                case 'f':
                    written.Append('\f');
                    break;
                case 'n':
                    written.Append('\n');
                    break;
                case 'r':
                    written.Append('\r');
                    break;
                case 't':
                    written.Append('\t');
                    break;
                case 'u':
                {
                    var code = 0;
                    for (var i = 0; i < 4; i++)
                    {
                        if (++at >= text.Length || text[at] == '"')
                            throw MException.Format("The JSON has a character that lacks digits.");
                        if (!char.IsAsciiHexDigit(text[at]))
                            throw Wrong();
                        code = code * 16 + Convert.ToInt32(text[at].ToString(), 16);
                    }
                    written.Append((char)code);
                    break;
                }
                default:
                    throw Wrong("\\" + text[at]);
            }
            at++;
        }
    }

    MNumber Number()
    {
        var start = at;
        if (text[at] == '-')
            at++;
        var digits = at;
        if (at < text.Length && text[at] == '0')
            at++;
        else
            SkipDigits();
        if (at == digits)
            throw Wrong();
        if (at < text.Length && text[at] == '.')
        {
            at++;
            SkipDigits();
        }
        if (at < text.Length && text[at] is 'e' or 'E')
        {
            at++;
            if (at < text.Length && text[at] is '+' or '-')
                at++;
            var power = at;
            SkipDigits();
            if (at == power)
                throw Wrong();
        }
        var number = MNumber.FromLiteral(text.AsSpan(digits, at - digits));
        return digits == start ? number : number.Negated;
    }

    void SkipDigits()
    {
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
    }
}
