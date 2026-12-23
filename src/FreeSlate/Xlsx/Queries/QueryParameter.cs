using System.Text;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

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
        if (!formula.Contains("IsParameterQuery", StringComparison.Ordinal) || SectionText.Read(formula) is not { Root: BinaryExpression { Operator: MashupOperator.Meta, Right: RecordExpression said } root } read
            || Text("IsParameterQuery") != "true")
            return null;
        var values = Said("List") is ListExpression list ? list.Items.Select(read.TextOf).ToList() : null;
        return new QueryParameter(read.TextOf(root.Left), Said("Type") is LiteralExpression { Value: MText type } ? type.Text : "Any", Text("IsParameterQueryRequired") == "true", values,
            (Said("ExpressionIdentifier") as NameExpression)?.Name, Text("DefaultValue"));

        MashupExpression? Said(string field) => said.Fields.FirstOrDefault(f => f.Name.Name == field)?.Value;
        string? Text(string field) => Said(field) is { } value ? read.TextOf(value) : null;
    }

    /// <summary>The formula of a query that is the parameter.</summary>
    public override string ToString()
    {
        var made = new StringBuilder(Value).Append(" meta [IsParameterQuery=true, ");
        if (Values is { Count: > 0 })
            made.Append("List={").AppendJoin(", ", Values).Append("}, ");
        if (ValuesQuery != null)
            made.Append("ExpressionIdentifier=").Append(MashupNames.Text(ValuesQuery)).Append(", ");
        if (Default != null)
            made.Append("DefaultValue=").Append(Default).Append(", ");
        return made.Append("Type=").Append(MWriter.TextText(Type)).Append(", IsParameterQueryRequired=").Append(Required ? "true" : "false").Append(']').ToString();
    }
}
