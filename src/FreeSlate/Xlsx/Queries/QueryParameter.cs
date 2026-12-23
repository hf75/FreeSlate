using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What makes a query a parameter: a value with a record behind the word meta that says so
/// ("North" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]). Values are expressions of the language M.
/// </summary>
/// <param name="Value">The value it has now, as the language writes it ("North" with its quotation marks, 42, #date(2024, 5, 1)).</param>
/// <param name="Type">What values it takes, in the words of the language's editor: Any, Text, Number, Logical, Date, DateTime, DateTimeZone, Time, Duration, Binary.</param>
/// <param name="Required">Whether it has to have a value.</param>
/// <param name="Values">The values suggested; none where any may be typed.</param>
/// <param name="ValuesQuery">The query that gives a list of the values suggested; null for none.</param>
/// <param name="Default">The value it had first; null where nobody said.</param>
public sealed record QueryParameter(string Value, string Type = "Any", bool Required = true, IReadOnlyList<string>? Values = null, string? ValuesQuery = null, string? Default = null)
{
    /// <summary>Reads a formula; null for one that is no parameter.</summary>
    internal static QueryParameter? Read(string formula)
    {
        if (!formula.Contains("IsParameterQuery", StringComparison.Ordinal) || MLexer.Read(formula, out _) is not { } tokens)
            return null;
        // The last meta outside of brackets.
        var (depth, meta) = (0, -1);
        for (var i = 0; i < tokens.Count; i++)
        {
            if (tokens[i].Is("(") || tokens[i].Is("[") || tokens[i].Is("{"))
                depth++;
            else if (tokens[i].Is(")") || tokens[i].Is("]") || tokens[i].Is("}"))
                depth--;
            else if (depth == 0 && tokens[i].Is("meta"))
                meta = i;
        }
        if (meta < 1 || !tokens[meta + 1].Is("["))
            return null;
        var fields = new Dictionary<string, (int From, int To)>(StringComparer.Ordinal);
        for (var i = meta + 2; tokens[i].Kind == MTokenKind.Name && tokens[i + 1].Is("=");)
        {
            var (field, from) = (tokens[i].Value, i + 2);
            for (i = from, depth = 0; tokens[i].Kind != MTokenKind.End && (depth > 0 || !tokens[i].Is(",") && !tokens[i].Is("]")); i++)
            {
                if (tokens[i].Is("(") || tokens[i].Is("[") || tokens[i].Is("{"))
                    depth++;
                else if (tokens[i].Is(")") || tokens[i].Is("]") || tokens[i].Is("}"))
                    depth--;
            }
            if (tokens[i].Kind == MTokenKind.End || i == from)
                return null;
            fields.TryAdd(field, (from, i));
            if (tokens[i].Is(","))
                i++;
        }
        if (Text("IsParameterQuery") != "true")
            return null;
        List<string>? values = null;
        if (fields.TryGetValue("List", out var list) && tokens[list.From].Is("{"))
        {
            values = [];
            var start = list.From + 1;
            for (int i = start, inside = 0; i < list.To; i++)
            {
                if (inside == 0 && (tokens[i].Is(",") || tokens[i].Is("}")))
                {
                    if (i > start)
                        values.Add(formula[tokens[start].Start..tokens[i - 1].End]);
                    start = i + 1;
                }
                else if (tokens[i].Is("(") || tokens[i].Is("[") || tokens[i].Is("{"))
                    inside++;
                else if (tokens[i].Is(")") || tokens[i].Is("]") || tokens[i].Is("}"))
                    inside--;
            }
        }
        return new QueryParameter(formula[tokens[0].Start..tokens[meta - 1].End], fields.TryGetValue("Type", out var type) && tokens[type.From].Kind == MTokenKind.Text ? tokens[type.From].Value : "Any",
            Text("IsParameterQueryRequired") == "true", values, fields.TryGetValue("ExpressionIdentifier", out var other) && tokens[other.From].Kind == MTokenKind.Name ? tokens[other.From].Value : null, Text("DefaultValue"));

        string? Text(string field) => fields.TryGetValue(field, out var place) ? formula[tokens[place.From].Start..tokens[place.To - 1].End] : null;
    }

    /// <summary>The formula of a query that is the parameter.</summary>
    public override string ToString()
    {
        var made = new StringBuilder(Value).Append(" meta [IsParameterQuery=true, ");
        if (Values is { Count: > 0 })
            made.Append("List={").AppendJoin(", ", Values).Append("}, ");
        if (ValuesQuery != null)
            made.Append("ExpressionIdentifier=").Append(MLexer.Name(ValuesQuery)).Append(", ");
        if (Default != null)
            made.Append("DefaultValue=").Append(Default).Append(", ");
        return made.Append("Type=").Append(MLexer.Text(Type)).Append(", IsParameterQueryRequired=").Append(Required ? "true" : "false").Append(']').ToString();
    }
}
