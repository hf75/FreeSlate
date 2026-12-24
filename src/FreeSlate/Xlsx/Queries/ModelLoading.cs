using System.Globalization;
using FreeSlate.Mashup;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Queries that load into the workbook's data model, and the refresh of the model's tables with that of the workbook: the queries among them are
/// asked first, for the workbook as it was, then all tables are filled at once, so that relationships and pivot tables see the new rows together.
/// </summary>
static class ModelLoading
{
    static readonly DateTime First = new(1899, 12, 30);

    /// <summary>The tables of the model a connection fills: one, or all that come from somewhere for the connection of the model itself.</summary>
    public static List<ModelTable> Tables(WorkbookConnection connection)
    {
        var book = connection.Workbook;
        if (!book.HasModel || !connection.Exists || connection.Kind is not (ConnectionKind.Model or ConnectionKind.Worksheet or ConnectionKind.OleDb or ConnectionKind.Other))
            return [];
        var whole = connection.Kind == ConnectionKind.Model;
        return book.Model.Tables.Where(t => t.SourceKind is ModelSourceKind.Worksheet or ModelSourceKind.Query && (whole || DataModel.Same(t.Connection ?? "", connection.Known))).ToList();
    }

    /// <summary>
    /// Makes a table of the model of a query's rows, or fills the one it has: "Load to … Add this data to the Data Model". The table is called as
    /// the query, with a number behind it where the model has a table of the name.
    /// </summary>
    public static RefreshResult Load(Query query, Fetched fetched)
    {
        var book = query.Workbook;
        if (book.HasModel && book.Model.Tables.FirstOrDefault(t => t.SourceKind == ModelSourceKind.Query && DataModel.Same(t.Source ?? "", query.Name)) is { } known)
            return Apply(book, [known], [(known, fetched)])[0] is { Error: { } error } ? throw new InvalidOperationException(error) : new RefreshResult(Connection(known)) { ModelTable = known, Rows = fetched.Rows, Errors = fetched.Failing, Time = fetched.Time };
        ModelTable? made = null;
        book.AllOrNothing(() =>
        {
            made = book.Model.Load(query, Columns(fetched, book.Culture));
            foreach (var column in made.Columns)
                column.Format = Shown(column.Type, book.Culture);
            query.InModel(fetched);
        });
        return new RefreshResult(Connection(made!)) { ModelTable = made, Rows = fetched.Rows, Errors = fetched.Failing, Time = fetched.Time };
    }

    /// <summary>A query has another name: the model's table goes on to come from it, through a connection named like it.</summary>
    public static void Follow(Workbook book, string old, string name)
    {
        if (!book.HasModel || book.Model.Tables.Where(t => t.SourceKind == ModelSourceKind.Query && t.Source == old).ToList() is not { Count: > 0 } tables)
            return;
        // For the file it is a new table: what is kept of the old one says how the query of the old name is reached.
        foreach (var table in tables)
            (table.Source, table.Connection, table.Id, table.DataSourceId) = (name, book.Connections.Free(book.Connections.QueryName(name)), null, null);
        book.SettleModel();
    }

    static WorkbookConnection? Connection(ModelTable table) => table.Model.Book!.Connections[table.Connection ?? ""];

    /// <summary>Asks the queries among some tables of the model for their rows.</summary>
    /// <param name="said">What sources answered in this refresh.</param>
    public static Task<List<(ModelTable Table, Fetched Rows)>> Fetch(Workbook book, List<ModelTable> tables, RefreshOptions? options, MashupAnswers said, CancellationToken cancel) =>
        Fetching.Fetch(book, tables.FindAll(t => t.SourceKind == ModelSourceKind.Query), said, _ => true, async table =>
        {
            var connection = Connection(table);
            if (connection != null)
                options?.Progress?.Report(connection);
            return (table, book.Queries[table.Source ?? ""] is { } query ? await Fetching.Fetch(query, connection, false, said, cancel).ConfigureAwait(true)
                : new Fetched { Workbook = book, Connection = connection, Error = $"The query '{table.Source}' was not found.", Time = Fetching.Now(book) });
        });

    /// <summary>Fills tables of the model: those of queries with what these answered, the others from their sheets. One that cannot be filled keeps its rows.</summary>
    public static List<RefreshResult> Apply(Workbook book, List<ModelTable> tables, List<(ModelTable Table, Fetched Rows)> answers)
    {
        if (tables.Count == 0)
            return [];
        var (given, errors) = (new Dictionary<ModelTable, List<(string Name, ModelData Data)>>(), new Dictionary<ModelTable, string>());
        foreach (var (table, rows) in answers)
        {
            if (rows.Error is { } error)
            {
                rows.Query?.Failed(rows);
                errors[table] = error;
            }
            else
                given[table] = Columns(rows, book.Culture);
        }
        var which = tables.FindAll(t => t.SourceKind == ModelSourceKind.Worksheet || given.ContainsKey(t));
        try
        {
            if (which.Count > 0)
            {
                book.AllOrNothing(() =>
                {
                    foreach (var fault in book.Model.Refresh(which, given))
                        errors[fault.Table] = fault.Reason;
                    foreach (var (table, rows) in answers.Where(a => given.ContainsKey(a.Table) && !errors.ContainsKey(a.Table)))
                        rows.Query!.InModel(rows);
                });
            }
        }
        catch (InvalidOperationException refused)
        {
            foreach (var table in which)
                errors.TryAdd(table, refused.Message);
        }
        return tables.ConvertAll(table =>
        {
            var rows = answers.Find(a => a.Table == table).Rows;
            var error = errors.GetValueOrDefault(table);
            return new RefreshResult(Connection(table)) { ModelTable = table, Rows = error == null ? table.Rows : 0, Errors = error == null ? rows?.Failing ?? 0 : 0, Error = error, Time = rows?.Time ?? Fetching.Now(book) };
        });
    }

    /// <summary>
    /// How a new column of a query is shown (measured with a query of a column of each of M's types: money in the currency of the system, here in the
    /// workbook's; dates, logical values, all others in no format of their own).
    /// </summary>
    static string Shown(ModelType type, Culture culture) => type switch
    {
        ModelType.Date => "General Date",
        ModelType.TrueFalse => "\"TRUE\";\"TRUE\";\"FALSE\"",
        ModelType.Currency => $"#,0.00 \"{culture.CurrencySymbol}\";-#,0.00 \"{culture.CurrencySymbol}\";#,0.00 \"{culture.CurrencySymbol}\"",
        _ => "",
    };

    /// <summary>
    /// A query's rows as columns of the model: whole and decimal numbers, money, dates with times, logical values; anything else is text, also numbers in
    /// a column of any type (measured with a column of each of M's types: durations are decimal numbers of days, times are dates on the first day, dates
    /// with time zones lose these). A column of binary data Excel keeps without its content; here it is left out.
    /// </summary>
    static List<(string Name, ModelData Data)> Columns(Fetched fetched, Culture culture)
    {
        var table = fetched.Table!;
        var rows = (IReadOnlyList<object?[]>)table.Rows;
        var (columns, names) = (new List<(string, ModelData)>(), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        for (var c = 0; c < table.Columns.Count; c++)
        {
            var column = table.Columns[c];
            if (column.Type == SourceType.Hidden)
                continue;
            var type = column.Type switch
            {
                SourceType.Number or SourceType.Decimal or SourceType.Duration => ModelType.DecimalNumber,
                SourceType.WholeNumber => ModelType.WholeNumber,
                SourceType.Currency => ModelType.Currency,
                SourceType.Logical => ModelType.TrueFalse,
                SourceType.Date or SourceType.DateTime or SourceType.DateTimeZone or SourceType.Time => ModelType.Date,
                _ => ModelType.Text,
            };
            var header = SheetColumns.Name(column.Name);
            var name = header;
            for (var number = 2; !names.Add(name); number++)
                name = SheetColumns.Numbered(header, number);
            var place = c;
            columns.Add((name, ModelData.From(type, rows.Select(r => Value(place < r.Length ? r[place] : null, type, culture)))));
        }
        return columns.Count > 0 ? columns : throw new InvalidOperationException("The query returned no columns that the data model can hold.");
    }

    /// <summary>A value of a column; blank for null, for an error, and for one that is none of the column's type.</summary>
    static ModelValue Value(object? value, ModelType type, Culture culture)
    {
        if (value is null or DBNull or SourceError)
            return ModelValue.Blank;
        if (type == ModelType.Text)
            return ModelValue.Of(value as string ?? Text(value, culture));
        if (type == ModelType.Date)
        {
            DateTime? moment = value switch
            {
                DateTime at => at,
                DateOnly day => day.ToDateTime(TimeOnly.MinValue),
                DateTimeOffset at => at.DateTime,
                TimeOnly time => First + time.ToTimeSpan(),
                TimeSpan time => First + time,
                _ => null,
            };
            return moment is { } said ? ModelValue.OfDate((said - First).Ticks / (double)TimeSpan.TicksPerDay) : ModelValue.Blank;
        }
        if (type == ModelType.TrueFalse)
            return value is bool logical ? ModelValue.Of(logical) : ModelValue.Blank;
        try
        {
            if (value is TimeSpan span)
                value = span.Ticks / (double)TimeSpan.TicksPerDay;
            if (value is not (byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal))
                return ModelValue.Blank;
            switch (type)
            {
                case ModelType.WholeNumber:
                    return ModelValue.Of(Convert.ToInt64(value, CultureInfo.InvariantCulture));
                case ModelType.Currency:
                    return ModelValue.OfMoney(decimal.ToInt64(decimal.Round(Convert.ToDecimal(value, CultureInfo.InvariantCulture) * 10_000m, 0, MidpointRounding.ToEven)));
                default:
                    var number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    return double.IsFinite(number) ? ModelValue.Of(number) : ModelValue.Blank;
            }
        }
        catch (OverflowException)
        {
            return ModelValue.Blank;
        }
    }

    /// <summary>A value of a column of any kind, as the workbook's language writes it.</summary>
    static string Text(object value, Culture culture) => value switch
    {
        bool logical => logical ? "TRUE" : "FALSE",
        DateTime at => Model.Dax.DaxDates.Text((at - First).Ticks / (double)TimeSpan.TicksPerDay, culture),
        DateTimeOffset at => Model.Dax.DaxDates.Text((at.DateTime - First).Ticks / (double)TimeSpan.TicksPerDay, culture),
        DateOnly day => Model.Dax.DaxDates.Text((day.ToDateTime(TimeOnly.MinValue) - First).Ticks / (double)TimeSpan.TicksPerDay, culture),
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture).Replace(".", culture.DecimalSeparator.ToString(), StringComparison.Ordinal),
        _ => value.ToString() ?? "",
    };
}
