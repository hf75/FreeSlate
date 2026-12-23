namespace FreeSlate.Mashup;

/// <summary>
/// Reads the types in signatures of the library as M writes them. Unlike in formulas, names may be words of the language
/// ("(type as type) as text") and types those the library names ("nullable Int32.Type").
/// </summary>
sealed class SignatureReader(string text)
{
    int at;

    /// <summary>Reads a type; the whole text has to be one.</summary>
    public MType Type()
    {
        var type = Next();
        return at == text.Length ? type : throw Wrong();
    }

    MType Next()
    {
        if (Take("{"))
        {
            var item = Next();
            Need("}");
            return MListType.Of(item);
        }
        if (Take("["))
            return Fields();
        switch (Word())
        {
            case "nullable":
                return Next().Nullable;
            case "table" when Take("["):
            {
                // The columns of the key, not something M has a word for: "table [Id = number] key Id".
                var (columns, key) = ((MRecordType)Fields(), new List<string>());
                while (Take(key.Count == 0 ? "key " : "+"))
                    key.Add(Word());
                return key.Count == 0 ? MTableType.Of(columns) : MTableType.Of(columns, new MTableKey(key, true));
            }
            case "function" when Take("("):
                return Parameters();
            case var word:
                return MType.OfWord(word) ?? MType.Named.GetValueOrDefault(word) ?? throw new FormatException($"\"{word}\" is no type.");
        }
    }

    /// <summary>Fields behind the bracket that opens them, or columns.</summary>
    MType Fields()
    {
        var (names, fields) = (new List<string>(), new List<MField>());
        while (!Take("]"))
        {
            if (Take("..."))
            {
                Need("]");
                return MRecordType.Of(MKeys.Unique([.. names]), [.. fields], true);
            }
            var optional = Take("optional ");
            names.Add(Word());
            Need("=");
            fields.Add(new MField(Next(), optional));
            Take(",");
        }
        return MRecordType.Of(MKeys.Unique([.. names]), [.. fields], false);
    }

    MFunctionType Parameters()
    {
        var (names, types, required) = (new List<string>(), new List<MType>(), 0);
        while (!Take(")"))
        {
            if (!Take("optional "))
                required++;
            names.Add(Word());
            Need("as ");
            types.Add(Next());
            Take(",");
        }
        Need("as ");
        return new MFunctionType(MKeys.Unique([.. names]), types, required, Next());
    }

    string Word()
    {
        Skip();
        if (Take("#\""))
        {
            var close = text.IndexOf('"', at);
            var name = text[at..close];
            at = close + 1;
            return name;
        }
        var from = at;
        while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '.' or '_'))
            at++;
        return at > from ? text[from..at] : throw Wrong();
    }

    void Skip()
    {
        while (at < text.Length && text[at] == ' ')
            at++;
    }

    bool Take(string piece)
    {
        Skip();
        if (!text.AsSpan(at).StartsWith(piece, StringComparison.Ordinal))
            return false;
        at += piece.Length;
        return true;
    }

    void Need(string piece)
    {
        if (!Take(piece))
            throw Wrong();
    }

    FormatException Wrong() => new($"\"{text}\" is no signature.");
}
