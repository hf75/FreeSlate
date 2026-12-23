using System.Xml.Linq;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Model;

/// <summary>A table as Excel's engine describes it.</summary>
sealed class ModelDescription
{
    static readonly XNamespace Edm = "http://schemas.microsoft.com/ado/2008/09/edm";

    readonly List<Func<string>> facts = [];

    public required string Name { get; init; }
    public List<string> Columns { get; } = [];
    public int Rows;

    public IEnumerable<string> Facts() => facts.Select(f => f());

    /// <summary>
    /// Reads the description of a model in the conceptual schema definition language ([MS-CSDLBI]), which Excel's own field list goes by. It has everything
    /// but formulas; names that are no identifiers stand as captions beside made up ones.
    /// </summary>
    /// <param name="unseen">The hierarchies nobody sees, which the description does not tell from others.</param>
    public static List<ModelDescription> Read(XElement schema, Dictionary<(string, string), string> formulas, List<string> indicators, HashSet<string> unseen, out List<string> relationships)
    {
        var tables = new List<ModelDescription>();
        var columns = new Dictionary<(string Table, string Property), string>();
        var captions = new Dictionary<string, string>();
        foreach (var set in schema.Element(Edm + "EntityContainer")!.Elements(Edm + "EntitySet"))
        {
            var more = set.Element(Edm + "EntitySet");
            captions[After((string)set.Attribute("EntityType")!, '.')] = (string?)more?.Attribute("Caption") ?? (string)set.Attribute("Name")!;
        }
        foreach (var type in schema.Elements(Edm + "EntityType"))
        {
            var id = (string)type.Attribute("Name")!;
            var set = schema.Element(Edm + "EntityContainer")!.Elements(Edm + "EntitySet").First(s => After((string)s.Attribute("EntityType")!, '.') == id);
            var table = new ModelDescription { Name = captions[id] };
            var name = table.Name;
            var more = type.Element(Edm + "EntityType");
            var hidden = Flag(set.Element(Edm + "EntitySet"), "Hidden");
            foreach (var property in type.Elements(Edm + "Property"))
                columns[(id, (string)property.Attribute("Name")!)] = Caption(property);
            var dates = (string?)more?.Attribute("Contents") == "Time" ? "" : null;
            table.facts.Add(() => ModelFacts.Table(name, table.Rows, hidden, About(set), dates == null ? null : DateColumn(type)));
            foreach (var property in type.Elements(Edm + "Property"))
            {
                var caption = Caption(property);
                if (property.Element(Edm + "Measure") is { } measure)
                {
                    // The goal, state and trend of a key figure are measures of their own nobody sees.
                    if (indicators.Any(i => i.Split('\t')[2..5].Contains($"[Measures].[{caption}]")) && caption.StartsWith('_'))
                        continue;
                    var formula = formulas.GetValueOrDefault((name, caption), "?");
                    table.facts.Add(() => ModelFacts.Measure(name, caption, Format(measure), Flag(measure, "Hidden"), About(property), formula));
                    if (indicators.Find(i => i.StartsWith($"{name}\t{caption}\t", StringComparison.Ordinal)) is { } indicator)
                    {
                        var parts = indicator.Split('\t');
                        table.facts.Add(() => ModelFacts.Kpi(name, caption, Of(parts[2]), Of(parts[3]), Of(parts[4]), parts[5], parts[6]));
                    }

                    string Of(string reference) => reference.Length == 0 ? "" : reference["[Measures].[".Length..^1] is ['_', ..] helper ? formulas.GetValueOrDefault((name, helper), "?") : reference["[Measures].".Length..];
                    continue;
                }
                var look = property.Element(Edm + "Property");
                if ((string?)look?.Attribute("Contents") == "RowNumber")
                    continue;
                table.Columns.Add(caption);
                var sorted = look?.Element(Edm + "OrderBy")?.Element(Edm + "PropertyRef") is { } by ? columns[(id, (string)by.Attribute("Name")!)] : null;
                var contents = (string?)look?.Attribute("Contents") ?? "";
                if (dates != null && contents == "Date" && caption == DateColumn(type))
                    contents = "";
                table.facts.Add(() => ModelFacts.Column(name, caption, TypeOf((string)property.Attribute("Type")!), Format(look), Flag(look, "Hidden"), contents, sorted, About(property),
                    formulas.GetValueOrDefault((name, caption))));
            }
            foreach (var hierarchy in more?.Elements(Edm + "Hierarchy") ?? [])
            {
                table.facts.Add(() => ModelFacts.Hierarchy(name, Caption(hierarchy), unseen.Contains($"[{name}].[{Caption(hierarchy)}]"), About(hierarchy),
                    hierarchy.Elements(Edm + "Level").Select(l => (Caption(l), columns[(id, (string)l.Element(Edm + "Source")!.Element(Edm + "PropertyRef")!.Attribute("Name")!)]))));
            }
            tables.Add(table);
        }

        // An association tells the tables; which columns, the names of the ends' roles do: Sales_Customer and Customers_Key.
        relationships = [];
        foreach (var association in schema.Elements(Edm + "Association"))
        {
            var ends = association.Elements(Edm + "End").Select(e => (Table: After((string)e.Attribute("Type")!, '.'), Role: (string)e.Attribute("Role")!, Many: (string)e.Attribute("Multiplicity")! == "*")).ToList();
            var (many, one) = ends[0].Many ? (ends[0], ends[1]) : (ends[1], ends[0]);
            var set = schema.Element(Edm + "EntityContainer")!.Elements(Edm + "AssociationSet").FirstOrDefault(s => After((string)s.Attribute("Association")!, '.') == (string)association.Attribute("Name")!);
            relationships.Add(ModelFacts.Relationship(End(many.Table, many.Role), End(one.Table, one.Role), (string?)set?.Element(Edm + "AssociationSet")?.Attribute("State") != "Inactive"));
        }
        return tables;

        string End(string table, string role)
        {
            // A second relationship to a column gives it a number: Dates_Date2.
            var column = role[(table.Length + 1)..];
            if (!columns.ContainsKey((table, column)) && column.TrimEnd("0123456789".ToCharArray()) is var plain && columns.ContainsKey((table, plain)))
                column = plain;
            return $"{captions[table]}[{columns.GetValueOrDefault((table, column), column)}]";
        }
    }

    /// <summary>The column that has the dates of a table of dates.</summary>
    static string DateColumn(XElement type) =>
        type.Elements(Edm + "Property").FirstOrDefault(p => (string?)p.Element(Edm + "Property")?.Attribute("Contents") == "Date") is { } property ? Caption(property) : "?";

    static string Caption(XElement of) =>
        (string?)(of.Element(Edm + "Property") ?? of.Element(Edm + "Measure"))?.Attribute("Caption") ?? (string?)of.Attribute("Caption") ?? (string)of.Attribute("Name")!;

    static string About(XElement of) => of.Element(Edm + "Documentation")?.Element(Edm + "Summary")?.Value ?? "";

    /// <summary>A format as the model writes it: the description has the named ones of dates by the letters .NET has for them.</summary>
    static string Format(XElement? look) => ((string?)look?.Attribute("FormatString") ?? "") switch
    {
        "G" => "General Date",
        "d" => "Short Date",
        "D" => "Long Date",
        "t" => "Short Time",
        "T" => "Long Time",
        var other => other,
    };

    static bool Flag(XElement? of, string name) => (string?)of?.Attribute(name) == "true";

    static string After(string text, char sign) => text[(text.LastIndexOf(sign) + 1)..];

    static ModelType TypeOf(string name) => name switch
    {
        "Int64" => ModelType.WholeNumber,
        "Double" => ModelType.DecimalNumber,
        "Decimal" => ModelType.Currency,
        "DateTime" => ModelType.Date,
        "Boolean" => ModelType.TrueFalse,
        "String" => ModelType.Text,
        "Binary" => ModelType.Binary,
        _ => throw new FormatException("What type is " + name + "?"),
    };
}
