using System.Globalization;
using System.Text;
using System.Text.Json;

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
public sealed class Query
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
    /// <exception cref="InvalidOperationException">There is a query of the name, or the name is none.</exception>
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
                mashup.Section = mashup.Section.Rename(mashup.Section.Find(old), value);
                mashup.Metadata.Rename(old, value);
                if (mashup.Metadata.Time(value, "FillLastUpdated") != null)
                    mashup.Metadata.SetFlag(value, "NameUpdatedAfterFill", true);
            });
            // Read back, so that the query knows its name by what the part says and undoing gives it the old one.
            _ = queries.Current;
            foreach (var connection in loading)
                connection.Follow(old, value);
        }
    }

    /// <summary>The query's formula in the language M. A text that is none is kept as well, as Excel does: the query fails then.</summary>
    public string Formula
    {
        get => Now.Section.Formula(index);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value == Formula)
                return;
            Change(mashup =>
            {
                mashup.Section = mashup.Section.SetFormula(mashup.Section.Find(name), value);
                mashup.Metadata.SetSteps(name, WorkbookQueries.StepsOf(value));
            });
        }
    }

    /// <summary>What the query is for; empty where nobody said.</summary>
    public string Description
    {
        get => Now.Section.Description(index) ?? "";
        set
        {
            if (value != Description)
                Change(mashup => mashup.Section = mashup.Section.SetDescription(mashup.Section.Find(name), value));
        }
    }

    /// <summary>The steps of the formula; none where it is no let expression.</summary>
    public QuerySteps Steps { get; }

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
    public bool IsFunction => Now.Metadata.Flag(name, "IsFunctionQuery") || LastResult == QueryResult.Function || MNames.Read(Formula) is { IsFunction: true };

    /// <summary>What the query gave when it was loaded last.</summary>
    public QueryResult LastResult => Now.Metadata.Text(name, "ResultType") switch
    {
        null or "" => QueryResult.Unknown,
        "Exception" => QueryResult.Error,
        var said => Enum.TryParse<QueryResult>(said, out var result) ? result : QueryResult.Other,
    };

    /// <summary>When the query was loaded last, in the time of the world (UTC); null where it was not.</summary>
    public DateTime? LastLoaded => Now.Metadata.Time(name, "FillLastUpdated");

    /// <summary>How many rows the last load brought; null where nobody counted.</summary>
    public long? LastRows => Now.Metadata.Number(name, "FillCount");

    /// <summary>In how many rows the last load met errors, whose cells are empty.</summary>
    public long LastErrors => Now.Metadata.Number(name, "FillErrorCount") ?? 0;

    /// <summary>The error that ended the last load; null where none did.</summary>
    public string? LastError => Now.Metadata.Text(name, "FillStatus") == "Error" || LastResult == QueryResult.Error ? Now.Metadata.Text(name, "FillErrorMessage") : null;

    /// <summary>The columns the last load brought, those a sheet cannot show among them.</summary>
    public IReadOnlyList<SourceColumn> LastColumns
    {
        get
        {
            var (names, types) = (Now.Metadata.Text(name, "FillColumnNames"), Now.Metadata.Text(name, "FillColumnTypes"));
            if (string.IsNullOrEmpty(names))
                return [];
            try
            {
                using var said = JsonDocument.Parse(names);
                var codes = Convert.FromBase64String(types ?? "");
                return [.. said.RootElement.EnumerateArray().Select((e, i) => new SourceColumn(e.ToString(), i < codes.Length ? Codes.GetValueOrDefault(codes[i], SourceType.Any) : SourceType.Any))];
            }
            catch (Exception e) when (e is JsonException or FormatException or InvalidOperationException)
            {
                return [];
            }
        }
    }

    /// <summary>The numbers the types of columns have in a query's data, measured with a column of each.</summary>
    static readonly Dictionary<byte, SourceType> Codes = new()
    {
        [0] = SourceType.Any, [1] = SourceType.Logical, [3] = SourceType.WholeNumber, [4] = SourceType.Percentage, [5] = SourceType.Number, [6] = SourceType.Text, [7] = SourceType.DateTime,
        [8] = SourceType.DateTimeZone, [9] = SourceType.Date, [0x0A] = SourceType.Time, [0x0B] = SourceType.Duration, [0x0D] = SourceType.WholeNumber, [0x11] = SourceType.Currency,
    };

    /// <summary>Writes down what a load gave: of what columns, how many rows and errors, when.</summary>
    internal void Loaded(SourceTable? table, long rows, long errors, string? error, string? target, DateTime time) => Change(mashup =>
    {
        var data = mashup.Metadata;
        data.SetFlag(name, "BufferNextRefresh", true);
        data.SetFlag(name, "NameUpdatedAfterFill", false);
        data.SetText(name, "ResultType", table == null ? "Exception" : (table.Result is QueryResult.Unknown or QueryResult.Other ? QueryResult.Table : table.Result).ToString());
        data.SetFlag(name, "FilledCompleteResultToWorksheet", error == null && target != null);
        data[name, "FillCount"] = error == null ? "l" + rows.ToString(CultureInfo.InvariantCulture) : null;
        data[name, "FillErrorCount"] = error == null ? "l" + errors.ToString(CultureInfo.InvariantCulture) : null;
        data.SetText(name, "FillErrorCode", "Unknown");
        data[name, "FillErrorMessage"] = error == null ? null : "s" + error;
        data.SetTime(name, "FillLastUpdated", time);
        if (table != null && error == null)
        {
            data.SetText(name, "FillColumnTypes", Convert.ToBase64String([.. table.Columns.Select(c => Codes.FirstOrDefault(p => p.Value == c.Type).Key)]));
            data.SetText(name, "FillColumnNames", Names(table));
        }
        data.SetText(name, "FillStatus", error == null ? "Complete" : "Error");
        if (target != null)
            data.SetText(name, "FillTarget", target);
    });

    static string Names(SourceTable table)
    {
        using var made = new MemoryStream();
        using (var writer = new Utf8JsonWriter(made, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            writer.WriteStartArray();
            foreach (var column in table.Columns)
                writer.WriteStringValue(column.Name);
            writer.WriteEndArray();
        }
        return Encoding.UTF8.GetString(made.GetBuffer(), 0, (int)made.Length);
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
        mashup.Section = mashup.Section.Remove(mashup.Section.Find(name));
        mashup.Metadata.Remove(name);
    });

    public override string ToString() => name;
}
