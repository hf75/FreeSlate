using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// What Excel does with the section document of a workbook's queries (section Section1; shared Sales = let … in …;) beyond
/// the language itself: formulas that are none are kept, and a query's description stands in a record before it.
/// </summary>
static class SectionText
{
    /// <summary>The document of a workbook whose first query is still to come.</summary>
    public const string Empty = "section Section1;";

    const string About = "Description";

    /// <summary>Reads a formula; null for a text that is none.</summary>
    public static MashupFormula? Read(string formula)
    {
        try
        {
            return MashupFormula.Parse(formula);
        }
        catch (MashupSyntaxException)
        {
            return null;
        }
    }

    /// <summary>
    /// A formula as it stands in the document. A text that is no formula is written as the language writes what it cannot read:
    /// = #!"1 1" (measured: Excel takes any text for a formula, and says what is wrong with it only where the query is asked).
    /// </summary>
    public static string Written(string formula) => Read(formula) == null ? "#!" + MWriter.TextText(formula) : formula;

    /// <summary>The formula of a query as it was given.</summary>
    public static string Given(this MashupSection section, string name)
    {
        var formula = section.Formula(name) ?? "";
        return formula.StartsWith("#!", StringComparison.Ordinal) && Read(formula)?.Root is VerbatimExpression said ? said.Text : formula;
    }

    /// <summary>The record before a query, which Excel puts its description into; null for none.</summary>
    static RecordExpression? Record(MashupSection section, string name) => section.Root.Members.FirstOrDefault(m => m.Name.Name == name)?.Attributes;

    /// <summary>What a query's description says; empty where it has none.</summary>
    public static string Description(this MashupSection section, string name) =>
        Record(section, name)?.Fields.FirstOrDefault(f => f.Name.Name == About)?.Value is LiteralExpression { Value: MText said } ? said.Text : "";

    /// <summary>The record with a description alone; null for none.</summary>
    public static string? Described(string? description) => string.IsNullOrEmpty(description) ? null : $"[ {About} = {MWriter.TextText(description)} ]";

    /// <summary>Gives a query another description; what else stands in the record before it stays.</summary>
    public static void SetDescription(this MashupSection section, string name, string? description)
    {
        if (Record(section, name) is not { } record)
        {
            section.SetAttributes(name, Described(description));
            return;
        }
        var fields = record.Fields;
        var at = fields.TakeWhile(f => f.Name.Name != About).Count();
        var (start, end) = (record.Start, record.End);
        if (at < fields.Count && string.IsNullOrEmpty(description))
        {
            // The field goes with its comma, a record with nothing left in it goes too.
            (start, end) = at > 0 ? (fields[at - 1].End, fields[at].End) : (fields[0].Start, fields.Count > 1 ? fields[1].Start : fields[0].End);
            section.SetAttributes(name, fields.Count == 1 ? null : section.Text[record.Start..start] + section.Text[end..record.End]);
        }
        else if (at < fields.Count)
        {
            (start, end) = (fields[at].Value.Start, fields[at].Value.End);
            section.SetAttributes(name, section.Text[record.Start..start] + MWriter.TextText(description!) + section.Text[end..record.End]);
        }
        else if (!string.IsNullOrEmpty(description))
            section.SetAttributes(name, $"[ {About} = {MWriter.TextText(description)}{(fields.Count == 0 ? "" : ",")}{section.Text[(start + 1)..end]}");
    }
}
