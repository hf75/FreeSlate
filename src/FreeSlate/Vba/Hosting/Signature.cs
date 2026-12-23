using System.Globalization;

namespace FreeSlate.Vba;

/// <summary>Reads the signatures descriptions give members: "Address([RowAbsolute], [ReferenceStyle As XlReferenceStyle = xlA1]) As String".</summary>
static class Signature
{
    /// <summary>Reads one. Types nobody knows are objects; where the member is only named (<paramref name="isSupported"/> false), they may be anything.</summary>
    public static (VbaParameter[] Parameters, DataType Result, string ResultName) Read(string text, VbaType type, bool givesValue, bool isSupported)
    {
        var at = 0;
        var unknown = isSupported ? DataType.Object : DataType.Variant;
        Name(text, ref at);
        var parameters = new List<VbaParameter>();
        if (Try(text, ref at, '('))
        {
            while (!Try(text, ref at, ')'))
            {
                if (parameters.Count > 0)
                    Need(text, ref at, ',');
                parameters.Add(Parameter(text, ref at, type, unknown));
            }
        }
        var result = givesValue ? DataType.Variant : DataType.Empty;
        var resultName = givesValue ? "Variant" : "";
        if (Word(text, ref at, "As"))
            (result, resultName) = Type(text, ref at, type, unknown);
        Blanks(text, ref at);
        return at == text.Length ? ([.. parameters], result, resultName) : throw Wrong(text, at);
    }

    /// <summary>The types a member's signature names that no library knows.</summary>
    public static IEnumerable<string> Unknown(VbaTypeMember member)
    {
        if (!member.IsSupported)
            yield break;
        foreach (var parameter in member.ParameterList)
        {
            if (IsUnknown(parameter.Type, parameter.TypeName))
                yield return parameter.TypeName;
        }
        if (IsUnknown(member.Result, member.ResultType))
            yield return member.ResultType;

        static bool IsUnknown(DataType type, string name) => (type.IsArray ? type.Element! : type) is { Kind: VbaKind.Object, Class: null } && !name.StartsWith("Object", StringComparison.OrdinalIgnoreCase);
    }

    static VbaParameter Parameter(string text, ref int at, VbaType type, DataType unknown)
    {
        var optional = Try(text, ref at, '[');
        var byReference = Word(text, ref at, "ByRef");
        if (!byReference)
            Word(text, ref at, "ByVal");
        var all = Word(text, ref at, "ParamArray");
        var name = Name(text, ref at);
        var isArray = Try(text, ref at, '(');
        if (isArray)
            Need(text, ref at, ')');
        var (kind, typeName) = Word(text, ref at, "As") ? Type(text, ref at, type, unknown) : (DataType.Variant, "Variant");
        if (isArray && !all)
            kind = DataType.ArrayOf(kind);
        var value = VbaValue.Missing;
        if (Try(text, ref at, '='))
            value = Value(text, ref at, type, kind);
        if (optional)
            Need(text, ref at, ']');
        return new VbaParameter(name, kind) { typeName = typeName, IsOptional = optional || all, IsByRef = byReference, IsParamArray = all, Default = value };
    }

    static (DataType Type, string Name) Type(string text, ref int at, VbaType type, DataType unknown)
    {
        var name = Name(text, ref at);
        while (Try(text, ref at, '.'))
            name += "." + Name(text, ref at);
        var found = Simple(name) ?? type.Library?.Resolve(name) ?? (name.Equals(type.Name, StringComparison.OrdinalIgnoreCase) ? DataType.Of(type) : unknown);
        if (!Try(text, ref at, '('))
            return (found, name);
        Need(text, ref at, ')');
        return (DataType.ArrayOf(found), name + "()");
    }

    /// <summary>A type of the language by its name.</summary>
    public static DataType? Simple(string name) => name.ToUpperInvariant() switch
    {
        "VARIANT" or "ANY" => DataType.Variant,
        "STRING" => DataType.Text,
        "LONG" => DataType.Long,
        "BOOLEAN" => DataType.Boolean,
        "DOUBLE" => DataType.Double,
        "OBJECT" => DataType.Object,
        "INTEGER" => DataType.Integer,
        "BYTE" => DataType.Of(VbaKind.Byte),
        "SINGLE" => DataType.Of(VbaKind.Single),
        "DATE" => DataType.Of(VbaKind.Date),
        "CURRENCY" => DataType.Of(VbaKind.Currency),
        "DECIMAL" => DataType.Of(VbaKind.Decimal),
        "LONGLONG" or "LONGPTR" => DataType.Of(VbaKind.LongLong),
        _ => null,
    };

    static VbaValue Value(string text, ref int at, VbaType type, DataType kind)
    {
        Blanks(text, ref at);
        if (at < text.Length && text[at] == '"')
        {
            var end = text.IndexOf('"', at + 1);
            if (end < 0)
                throw Wrong(text, at);
            var value = text[(at + 1)..end];
            at = end + 1;
            return value;
        }
        var from = at;
        while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '-' or '+' or '.' or '&'))
            at++;
        var word = text[from..at];
        VbaValue found;
        if (word.Equals("True", StringComparison.OrdinalIgnoreCase) || word.Equals("False", StringComparison.OrdinalIgnoreCase))
            found = word[0] is 'T' or 't';
        else if (word.Equals("Nothing", StringComparison.OrdinalIgnoreCase))
            return VbaValue.Nothing;
        else if (int.TryParse(word, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var whole))
            found = whole;
        else if (double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            found = number;
        else if (type.Library == null || !type.Library.ResolveConstant(word, out found))
            throw new FormatException($"\"{text}\" names {word}, which is no value.");
        return kind.IsVariant || kind.IsObject ? found : VbaRegion.English.Convert(found, kind.Kind);
    }

    static string Name(string text, ref int at)
    {
        Blanks(text, ref at);
        var from = at;
        while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '$'))
            at++;
        return at > from ? text[from..at] : throw Wrong(text, at);
    }

    static bool Word(string text, ref int at, string word)
    {
        Blanks(text, ref at);
        if (at + word.Length > text.Length || !text.AsSpan(at, word.Length).Equals(word, StringComparison.OrdinalIgnoreCase) || at + word.Length < text.Length && (char.IsLetterOrDigit(text[at + word.Length]) || text[at + word.Length] == '_'))
            return false;
        at += word.Length;
        return true;
    }

    static bool Try(string text, ref int at, char sign)
    {
        Blanks(text, ref at);
        if (at >= text.Length || text[at] != sign)
            return false;
        at++;
        return true;
    }

    static void Need(string text, ref int at, char sign)
    {
        if (!Try(text, ref at, sign))
            throw Wrong(text, at);
    }

    static void Blanks(string text, ref int at)
    {
        while (at < text.Length && text[at] == ' ')
            at++;
    }

    static FormatException Wrong(string text, int at) => new($"\"{text}\" is no signature: see character {at + 1}.");
}
