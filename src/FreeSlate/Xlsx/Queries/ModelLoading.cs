using System.Globalization;
using FreeSlate.Mashup;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Queries and connections that load into the workbook's data model, and the refresh of the model's tables with that of the workbook: the queries and
/// sources among them are asked first, for the workbook as it was, then all tables are filled at once, so that relationships and pivot tables see the
/// new rows together.
/// </summary>
static class ModelLoading
{
    static readonly DateTime First = new(1899, 12, 30);

    /// <summary>The tables of the model a refresh of a connection fills: its own, or all that come from somewhere for the connection of the model itself.</summary>
    public static List<ModelTable> Tables(WorkbookConnection connection) => [.. connection.ModelTables.Where(CanFill)];

    /// <summary>Whether the rows of a table can be had anew: from a sheet, from a query, or from a source the model says what to ask.</summary>
    public static bool CanFill(ModelTable table) => table.SourceKind is ModelSourceKind.Worksheet or ModelSourceKind.Query || table.IsOutside;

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
            Format(made);
            query.InModel(fetched);
        });
        return new RefreshResult(Connection(made!)) { ModelTable = made, Rows = fetched.Rows, Errors = fetched.Failing, Time = fetched.Time };
    }

    static void Format(ModelTable made)
    {
        foreach (var column in made.Columns)
            column.Format = Shown(column.Type, made.Model.Book!.Culture);
    }

    /// <summary>
    /// Puts what a connection of OLE DB gives into the model: each of the tables its command names, or one of the rows of its statement. How the source is
    /// reached and what is asked stands in the model from then on. (Measured with Connections.Add2 and Model.AddConnection.)
    /// </summary>
    /// <param name="isRelated">Whether the tables are related as the source says.</param>
    /// <param name="isCopied">Whether the model gets a connection of its own, with a number behind its name, and this one stays as it is.</param>
    /// <returns>What became of the first of the tables.</returns>
    /// <exception cref="InvalidOperationException">The source gave an error, or nothing answers for it; the connection is what it was then.</exception>
    public static async Task<RefreshResult> Load(WorkbookConnection connection, bool isRelated, bool isCopied, RefreshOptions? options, CancellationToken cancel)
    {
        var (book, command, reached) = (connection.Workbook, connection.Command, connection.FullConnectionString);
        if (connection.Kind != ConnectionKind.OleDb)
            throw new NotSupportedException("Only queries and connections of OLE DB load into the data model, as in Excel: make a query of the source.");
        List<SourceName?> names = connection.CommandKind switch
        {
            _ when command.AsSpan().Trim().IsEmpty => throw new InvalidOperationException($"The connection {connection.Name} says nothing of what is wanted."),
            CommandKind.Sql => [null],
            CommandKind.Table => [SourceName.Named(command)],
            CommandKind.Tables => [.. SourceName.List(command)],
            var kind => throw new NotSupportedException($"The data model takes a statement or the names of tables; the command of the connection {connection.Name} is of the kind {kind}."),
        };
        options?.Progress?.Report(connection);
        var made = new List<(ModelTable Table, Fetched Rows)>();
        foreach (var name in names)
        {
            var table = book.Model.Outside(connection.Name, reached, name, name == null ? command.Trim() : null, made.FirstOrDefault().Table);
            var rows = await Fetching.Fetch(table, connection, cancel).ConfigureAwait(true);
            cancel.ThrowIfCancellationRequested();
            made.Add(rows.Error is { } error ? throw new InvalidOperationException(error) : (table, rows));
        }
        if (options?.Step is { } step)
            book.History.Begin(step);
        WorkbookConnection? own = null;
        book.AllOrNothing(() =>
        {
            own = isCopied ? book.Connections.Add(connection.Name, 100, connection.Description, (_, _) => { }) : connection;
            own.IntoModel();
            foreach (var (table, rows) in made)
            {
                table.Connection = own.Name;
                Join(table, rows);
            }
            if (isRelated)
                Relate(made);
            book.SettleModel();
        });
        var (first, fetched) = made[0];
        return new RefreshResult(own) { ModelTable = first, Rows = fetched.Rows, Errors = fetched.Failing, Time = fetched.Time };
    }

    /// <summary>Takes a table that came from outside of the workbook into the model.</summary>
    static void Join(ModelTable table, Fetched rows)
    {
        table.Take(Columns(rows, table.Model.Book!.Culture));
        Format(table);
        table.Model.Join(table);
    }

    /// <summary>Relates tables that came together by the keys of their source. Those the model cannot have, as of columns with a value twice, are left out.</summary>
    static void Relate(List<(ModelTable Table, Fetched Rows)> made)
    {
        foreach (var (table, rows) in made)
        {
            foreach (var reference in rows.Table!.References)
            {
                var said = SourceName.Named(reference.Table);
                var other = made.Find(m => m.Table.InSource is { } name && (name.IsSame(said) || name.Last.Equals(reference.Table, StringComparison.OrdinalIgnoreCase))).Table;
                if (table[reference.Column] is not { } from || other?[reference.Key] is not { } to)
                    continue;
                try
                {
                    table.Model.Relate(from, to);
                }
                catch (InvalidOperationException)
                {
                }
            }
        }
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

    /// <summary>Asks the queries and sources of some tables of the model for their rows.</summary>
    /// <param name="said">What sources answered in this refresh.</param>
    /// <returns>The tables with their rows, those among them that connections were told to ask for since and the model does not have yet.</returns>
    public static async Task<List<(ModelTable Table, Fetched Rows)>> Fetch(Workbook book, List<ModelTable> tables, RefreshOptions? options, MashupAnswers said, CancellationToken cancel)
    {
        var answers = await Fetching.Fetch(book, tables.FindAll(t => t.SourceKind == ModelSourceKind.Query), said, _ => true, async table =>
        {
            var connection = Connection(table);
            if (connection != null)
                options?.Progress?.Report(connection);
            return (Table: table, Rows: book.Queries[table.Source ?? ""] is { } query ? await Fetching.Fetch(query, connection, false, said, cancel).ConfigureAwait(true)
                : new Fetched { Workbook = book, Connection = connection, Error = $"The query '{table.Source}' was not found.", Time = Fetching.Now(book) });
        }).ConfigureAwait(true);
        foreach (var own in tables.Where(t => t.IsOutside).GroupBy(t => t.Connection ?? "", StringComparer.OrdinalIgnoreCase).ToList())
        {
            var connection = book.Connections[own.Key];
            if (connection != null)
                options?.Progress?.Report(connection);
            var wanted = book.Model.Wanted.GetValueOrDefault(own.Key)?.Select(n => own.FirstOrDefault(t => t.InSource?.IsSame(n) == true) ?? book.Model.Outside(own.Key, own.First().Reached, n, null, own.First()));
            foreach (var table in wanted ?? own)
                answers.Add((table, await Fetching.Fetch(table, connection, cancel).ConfigureAwait(true)));
        }
        return answers;
    }

    /// <summary>
    /// Fills tables of the model: those of queries and sources with what these answered, the others from their sheets. One that cannot be filled keeps its
    /// rows. A connection that asks for other tables than before gets all of these, or keeps those it had.
    /// </summary>
    public static List<RefreshResult> Apply(Workbook book, List<ModelTable> tables, List<(ModelTable Table, Fetched Rows)> answers)
    {
        if (tables.Count == 0)
            return [];
        var model = book.Model;
        var (given, errors) = (new Dictionary<ModelTable, List<(string Name, ModelData Data)>>(), new Dictionary<ModelTable, string>());
        foreach (var (table, rows) in answers)
        {
            try
            {
                given[table] = Columns(rows.Error is { } error ? throw new InvalidOperationException(error) : rows, book.Culture);
            }
            catch (InvalidOperationException refused)
            {
                rows.Query?.Failed(rows);
                errors[table] = refused.Message;
            }
        }
        var (coming, going, changed) = (new List<(ModelTable Table, Fetched Rows)>(), new List<ModelTable>(), new List<string>());
        foreach (var own in answers.Where(a => a.Table.IsOutside && model.Wanted.ContainsKey(a.Table.Connection!)).GroupBy(a => a.Table.Connection!, StringComparer.OrdinalIgnoreCase).ToList())
        {
            var before = tables.FindAll(t => DataModel.Same(t.Connection ?? "", own.Key));
            if (own.Select(a => errors.GetValueOrDefault(a.Table)).FirstOrDefault(e => e != null) is { } error)
            {
                foreach (var table in before)
                {
                    given.Remove(table);
                    errors.TryAdd(table, error);
                }
                continue;
            }
            changed.Add(own.Key);
            coming.AddRange(own.Where(a => !before.Contains(a.Table)));
            going.AddRange(before.Where(t => !own.Any(a => a.Table == t)));
        }
        var which = tables.FindAll(t => t.SourceKind == ModelSourceKind.Worksheet || given.ContainsKey(t));
        try
        {
            if (which.Count + changed.Count > 0)
            {
                book.AllOrNothing(() =>
                {
                    foreach (var connection in changed)
                        model.Want(connection, null);
                    foreach (var table in going)
                        model.Remove(table);
                    foreach (var (table, rows) in coming)
                        Join(table, rows);
                    foreach (var fault in model.Refresh(which, given))
                        errors[fault.Table] = fault.Reason;
                    foreach (var (table, rows) in answers.Where(a => given.ContainsKey(a.Table) && !errors.ContainsKey(a.Table)))
                        rows.Query?.InModel(rows);
                });
                tables = [.. tables.Except(going), .. coming.Select(c => c.Table)];
            }
        }
        catch (InvalidOperationException refused)
        {
            foreach (var table in which.Concat(going))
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
    /// Rows as columns of the model: whole and decimal numbers, money, dates with times, logical values; anything else is text, also numbers in a query's
    /// column of any type (measured with a column of each of M's types: durations are decimal numbers of days, times are dates on the first day, dates
    /// with time zones lose these). A column of binary data Excel keeps without its content; here it is left out. A column of which another source says no
    /// type has the one all of its values are of.
    /// </summary>
    static List<(string Name, ModelData Data)> Columns(Fetched fetched, Culture culture)
    {
        var table = fetched.Table!;
        var rows = (IReadOnlyList<object?[]>)table.Rows;
        var (columns, names) = (new List<(string, ModelData)>(), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        for (var c = 0; c < table.Columns.Count; c++)
        {
            var (column, place) = (table.Columns[c], c);
            var said = column.Type == SourceType.Any && fetched.Query == null ? TypeOf(rows.Select(r => place < r.Length ? r[place] : null)) : column.Type;
            if (said == SourceType.Hidden)
                continue;
            var type = said switch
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
            columns.Add((name, ModelData.From(type, rows.Select(r => Value(place < r.Length ? r[place] : null, type, culture)))));
        }
        return columns.Count > 0 ? columns : throw new InvalidOperationException($"The {(fetched.Query == null ? "source" : "query")} returned no columns that the data model can hold.");
    }

    /// <summary>The type all values of a column are of; any for several, or none.</summary>
    static SourceType TypeOf(IEnumerable<object?> values)
    {
        var type = SourceType.Any;
        foreach (var value in values)
        {
            var own = value switch
            {
                null or DBNull or SourceError => SourceType.Any,
                bool => SourceType.Logical,
                byte or sbyte or short or ushort or int or uint or long or ulong => SourceType.WholeNumber,
                float or double or decimal => SourceType.Number,
                DateTime or DateOnly or DateTimeOffset or TimeOnly => SourceType.DateTime,
                TimeSpan => SourceType.Duration,
                byte[] => SourceType.Hidden,
                _ => SourceType.Text,
            };
            if (own == SourceType.Any || own == type)
                continue;
            if (type != SourceType.Any && (own, type) is not ((SourceType.WholeNumber, SourceType.Number) or (SourceType.Number, SourceType.WholeNumber)))
                return SourceType.Text;
            type = type == SourceType.Any ? own : SourceType.Number;
        }
        return type;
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
