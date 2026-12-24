using System.Globalization;
using System.Text;
using System.Text.Json;

namespace FreeSlate.Xlsx.Queries;

// Where a query loads, and what the file keeps of its last load.
public sealed partial class Query
{
    /// <summary>
    /// The tables and ranges the query fills; none where it loads nowhere, or into pivot tables or the data model alone.
    /// </summary>
    public IReadOnlyList<QueryTable> Tables
    {
        get
        {
            var name = Name;
            return [.. Workbook.QueryTableParts.All.Where(q => q.Connection?.QueryName == name)];
        }
    }

    /// <summary>
    /// Evaluates the query and puts its rows into a place it did not fill before, as Excel's "Close &amp; Load To" does: a
    /// table, a range, a pivot table. The places it fills already stay; "connection only" takes its tables away.
    /// </summary>
    /// <param name="place">Where the rows go; null for a table on a sheet of its own (<see cref="LoadPlace.NewSheet"/>).</param>
    /// <param name="options">What to do beside; null for nothing.</param>
    /// <param name="cancel">Ends the evaluation: nothing is changed then.</param>
    /// <exception cref="InvalidOperationException">The query ends in an error or gives no columns, or the place has no room; the message says it.</exception>
    public Task<RefreshResult> LoadAsync(LoadPlace? place = null, RefreshOptions? options = null, CancellationToken cancel = default)
    {
        _ = Now;
        return Loading.Load(this, place ?? LoadPlace.NewSheet, options, cancel);
    }

    /// <summary>Does what <see cref="LoadAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public RefreshResult Load(LoadPlace? place = null, RefreshOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => LoadAsync(place, options, cancel));

    /// <summary>
    /// Evaluates the query and gives its first rows as Excel's query editor shows them, with what the columns hold. Nothing is
    /// loaded, and nothing of the workbook changes. An error of a formula is part of the preview (<see cref="QueryPreview.Error"/>).
    /// </summary>
    /// <param name="options">What the preview is to show; null for the first 1,000 rows and a profile of their columns.</param>
    /// <param name="cancel">Ends the evaluation.</param>
    public Task<QueryPreview> PreviewAsync(PreviewOptions? options = null, CancellationToken cancel = default) => Previewing.Look(this, options, cancel);

    /// <summary>Does what <see cref="PreviewAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public QueryPreview Preview(PreviewOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => PreviewAsync(options, cancel));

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
        [0] = SourceType.Any, [1] = SourceType.Logical, [3] = SourceType.WholeNumber, [4] = SourceType.Decimal, [5] = SourceType.Number, [6] = SourceType.Text, [7] = SourceType.DateTime,
        [8] = SourceType.DateTimeZone, [9] = SourceType.Date, [0x0A] = SourceType.Time, [0x0B] = SourceType.Duration, [0x11] = SourceType.Currency,
        // Whole numbers of 32, 16 and 8 bits and numbers of single precision.
        [2] = SourceType.WholeNumber, [0x0C] = SourceType.WholeNumber, [0x0D] = SourceType.WholeNumber, [0x0E] = SourceType.Number,
    };

    /// <summary>
    /// Writes down what a refresh gave, of what columns, when, and where it went: into a table or a pivot table; of a plain
    /// range Excel says no more than of a query that loads nowhere (measured).
    /// </summary>
    /// <param name="pivot">The pivot table with its sheet's name before it.</param>
    /// <param name="cut">Whether the sheet had no room for all of the rows.</param>
    internal void Loaded(Fetched fetched, string? table, string? pivot, bool cut) => Change(mashup =>
    {
        var (data, source) = (mashup.Metadata, fetched.Table!);
        if (table != null || pivot != null || data.Text(name, "FillTarget") is not { } target || Workbook.Tables[target] == null)
        {
            data.SetFlag(name, "FillEnabled", table != null);
            data.SetText(name, "FillObjectType", table != null ? "Table" : pivot != null ? "PivotTable" : "ConnectionOnly");
            data[name, "FillTarget"] = table == null ? null : "s" + table;
            data[name, "PivotObjectName"] = pivot == null ? null : "s" + pivot;
            data.SetFlag(name, "FilledCompleteResultToWorksheet", table != null && !cut);
        }
        data.SetFlag(name, "BufferNextRefresh", true);
        data.SetFlag(name, "NameUpdatedAfterFill", false);
        data.SetText(name, "ResultType", (source.Result is QueryResult.Unknown or QueryResult.Other ? QueryResult.Table : source.Result).ToString());
        data[name, "FillCount"] = "l" + fetched.Rows.ToString(CultureInfo.InvariantCulture);
        data[name, "FillErrorCount"] = "l" + (fetched.Cells?.Errors ?? 0).ToString(CultureInfo.InvariantCulture);
        data.SetText(name, "FillErrorCode", "Unknown");
        data[name, "FillErrorMessage"] = null;
        data.SetTime(name, "FillLastUpdated", fetched.Time);
        data.SetText(name, "FillColumnTypes", Convert.ToBase64String([.. source.Columns.Select(c => c.Code ?? Codes.FirstOrDefault(p => p.Value == c.Type).Key)]));
        data.SetText(name, "FillColumnNames", Names(source));
        data.SetText(name, "FillStatus", "Complete");
        if (data[name, "AddedToDataModel"] == null)
            data.SetFlag(name, "AddedToDataModel", false);
    });

    /// <summary>Writes down what a refresh gave for the data model.</summary>
    internal void InModel(Fetched fetched)
    {
        Loaded(fetched, null, null, false);
        Change(mashup => mashup.Metadata.SetFlag(name, "AddedToDataModel", true));
    }

    /// <summary>Writes down that the table the query loads into has a name somebody gave it, not the query's.</summary>
    internal void Named(string table) => Change(mashup =>
    {
        mashup.Metadata.SetText(name, "FillTarget", table);
        mashup.Metadata.SetFlag(name, "FillTargetNameCustomized", true);
    });

    /// <summary>Follows a table that got another name, where it is the one the query is noted to load into.</summary>
    internal void Follow(Table table)
    {
        if (Now.Metadata.Text(name, "FillTarget") is { } target && target != table.Name && (Workbook.Tables[target] is not { } other || ReferenceEquals(other, table)))
            Named(table.Name);
    }

    /// <summary>The pivot table the query loads into by its notes, with its sheet's name before it; null where it loads into none.</summary>
    internal string? Pivot => Now.Metadata.Text(name, "PivotObjectName");

    /// <summary>Follows that pivot table, whose sheet or which itself got another name (measured).</summary>
    internal void Follow(string pivot)
    {
        if (Pivot != pivot)
            Change(mashup => mashup.Metadata.SetText(name, "PivotObjectName", pivot));
    }

    /// <summary>
    /// Writes down that the query gave no rows, an error or something no sheet shows, such as a function; what the last load
    /// brought is still said (measured).
    /// </summary>
    internal void Failed(Fetched fetched) => Change(mashup =>
    {
        var (data, error, time) = (mashup.Metadata, fetched.Error!, fetched.Time);
        data.SetText(name, "ResultType", fetched.Table is { Result: QueryResult.Function } ? "Function" : "Exception");
        data[name, "FillCount"] = "l0";
        data[name, "FillErrorCount"] = "l0";
        data.SetText(name, "FillErrorCode", "Unknown");
        data.SetText(name, "FillErrorMessage", error);
        data.SetTime(name, "FillLastUpdated", time);
        data.SetText(name, "FillStatus", "WaitingForExcelRefresh");
    });

    /// <summary>Writes down that the query loads nowhere any more, and where its table was: Excel offers that place again.</summary>
    internal void OnlyConnected(string? sheet = null, CellRef? cell = null) => Change(mashup =>
    {
        var data = mashup.Metadata;
        data.SetFlag(name, "FillEnabled", false);
        data.SetText(name, "FillObjectType", "ConnectionOnly");
        data[name, "FillTarget"] = null;
        data[name, "PivotObjectName"] = null;
        if (sheet == null || cell is not { } place)
            return;
        data.SetText(name, "RecoveryTargetSheet", sheet);
        data[name, "RecoveryTargetColumn"] = "l" + (place.Column + 1).ToString(CultureInfo.InvariantCulture);
        data[name, "RecoveryTargetRow"] = "l" + (place.Row + 1).ToString(CultureInfo.InvariantCulture);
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
}
