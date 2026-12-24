using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a query gave when it was loaded last.</summary>
public enum QueryResult
{
    /// <summary>Nobody knows: it was not loaded yet.</summary>
    Unknown,
    Table,
    Function,
    Number,
    Text,
    Logical,
    List,
    Record,
    Date,
    DateTime,
    DateTimeZone,
    Time,
    Duration,
    Binary,
    Type,
    Null,
    /// <summary>An error in place of a value.</summary>
    Error,
    /// <summary>Something else.</summary>
    Other,
}

/// <summary>A query of a workbook: a name and a formula in the language M.</summary>
public sealed partial class Query
{
    internal Query(WorkbookQueries queries)
    {
        this.queries = queries;
        Steps = new QuerySteps(this);
    }

    readonly WorkbookQueries queries;
    string name = "";
    int index = -1;

    /// <summary>The number Excel gives the query and never changes; null in files older than those numbers.</summary>
    internal string? Id { get; private set; }

    /// <summary>The name as it was read last, without asking whether the query changed since.</summary>
    internal string Known => name;

    /// <summary>Its place among the queries; -1 once it is gone.</summary>
    internal int Place => index;

    internal void Load(string name, string? id, int index) => (this.name, Id, this.index) = (name, id, index);

    internal void Gone() => index = -1;

    internal Workbook Workbook => queries.Workbook;

    /// <summary>The queries as the workbook's part says them now, with this one among them.</summary>
    Mashup Now => queries.Current is { } mashup && index >= 0 ? mashup : throw new InvalidOperationException($"The workbook has no query {name} any more.");

    /// <summary>Whether the workbook has the query still.</summary>
    public bool Exists => queries.Current != null && index >= 0;

    /// <summary>
    /// The query's name. A new one takes the place of the old in the formulas of the other queries, and in the connection
    /// that loads the query, whose name follows where it is the one Excel gave it ("Query - Sales"), as in Excel's list of
    /// queries. The query's table keeps its name.
    /// </summary>
    /// <remarks>Set by a macro (WorkbookQuery.Name) the connection keeps naming the old query in Excel, and refreshing it fails there.</remarks>
    /// <exception cref="InvalidOperationException">
    /// There is a query of the name, the name is none, or a query that uses this one has a step or a parameter of that name,
    /// which would take its place.
    /// </exception>
    public string Name
    {
        get
        {
            _ = Now;
            return name;
        }
        set
        {
            var old = Name;
            if (value == old)
                return;
            queries.Check(value);
            var loading = Workbook.Connections.Where(c => c.QueryName == old).ToList();
            queries.Change(mashup =>
            {
                mashup.Section.Rename(old, value);
                mashup.Metadata.Rename(old, value);
                if (mashup.Metadata.Time(value, "FillLastUpdated") != null)
                    mashup.Metadata.SetFlag(value, "NameUpdatedAfterFill", true);
            });
            // Read back, so that the query knows its name by what the part says and undoing gives it the old one.
            _ = queries.Current;
            foreach (var connection in loading)
                connection.Follow(old, value);
            ModelLoading.Follow(Workbook, old, value);
        }
    }

    /// <summary>The query's formula in the language M. A text that is none is kept as well, as Excel does: the query fails then.</summary>
    public string Formula
    {
        get => Now.Section.Given(name);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value == Formula)
                return;
            Change(mashup =>
            {
                mashup.Section.SetFormula(name, SectionText.Written(value));
                mashup.Metadata.SetSteps(name, WorkbookQueries.StepsOf(value));
            });
        }
    }

    /// <summary>
    /// The queries whose names the formula uses, each once, as Excel's "Query Dependencies" draws them; none where the formula
    /// is no text in M.
    /// </summary>
    public IReadOnlyList<Query> Uses
    {
        get
        {
            if (SectionText.Read(Formula) is not { } formula)
                return [];
            var section = Now.Section.Name;
            var names = formula.OuterNames.Concat(formula.Root.All.OfType<SectionNameExpression>().Where(n => n.Section.Name == section).Select(n => n.Member.Name)).Distinct(StringComparer.Ordinal);
            return [.. names.Select(n => queries.FirstOrDefault(q => q.Known == n)).OfType<Query>()];
        }
    }

    /// <summary>The queries whose formulas use this one.</summary>
    public IReadOnlyList<Query> UsedBy => [.. queries.Where(q => q.Uses.Contains(this))];

    /// <summary>What the query is for; empty where nobody said.</summary>
    public string Description
    {
        get => Now.Section.Description(name);
        set
        {
            if (value != Description)
                Change(mashup => mashup.Section.SetDescription(name, value));
        }
    }

    /// <summary>The steps of the formula; none where it is no let expression.</summary>
    public QuerySteps Steps { get; }

    /// <summary>What writes steps as Excel's query editor does: a method for each of its commands.</summary>
    /// <param name="step">The step the first command works on; null for the last.</param>
    public QueryEditor Edit(QueryStep? step = null) => new(this, step);

    /// <summary>What makes the query a parameter, a value others use and the user is asked for by itself; null for another query.</summary>
    /// <exception cref="InvalidOperationException">The value given is no expression.</exception>
    public QueryParameter? Parameter
    {
        get => QueryParameter.Read(Formula);
        set => Formula = value?.ToString() ?? (Parameter is { } parameter ? parameter.Value : Formula);
    }

    /// <summary>The group the query is put into; null where it is in none.</summary>
    public QueryGroup? Group
    {
        get => GroupId is { } id ? queries.Groups.FirstOrDefault(g => g.Id == id) : null;
        set
        {
            if (value != null && !queries.Groups.Any(g => g.Id == value.Id))
                throw new InvalidOperationException($"The workbook has no group {value.Name} any more.");
            Change(mashup => mashup.Metadata[name, "QueryGroupID"] = value == null ? null : "s" + value.Id.ToString());
        }
    }

    internal Guid? GroupId => Guid.TryParse(Now.Metadata.Text(name, "QueryGroupID"), out var id) ? id : null;

    /// <summary>Whether the query gives a function, which other queries call and no sheet can show.</summary>
    public bool IsFunction => Now.Metadata.Flag(name, "IsFunctionQuery") || LastResult == QueryResult.Function || SectionText.Read(Formula) is { Root: var root } && GivesFunction(root);

    static bool GivesFunction(MashupExpression expression)
    {
        while (true)
        {
            switch (expression)
            {
                case FunctionExpression or EachExpression:
                    return true;
                case ParenthesizedExpression inner:
                    expression = inner.Value;
                    break;
                case BinaryExpression { Operator: MashupOperator.Meta } described:
                    expression = described.Left;
                    break;
                default:
                    return false;
            }
        }
    }

    internal void Change(Action<Mashup> change)
    {
        _ = Now;
        queries.Change(change);
    }

    /// <summary>
    /// Takes the query out of the workbook. Queries that use it keep its name and fail from then on; its connection and its
    /// table stay with the rows of the last load, as Excel leaves them.
    /// </summary>
    public void Delete() => Change(mashup =>
    {
        mashup.Section.Remove(name);
        mashup.Metadata.Remove(name);
    });

    public override string ToString() => name;
}
