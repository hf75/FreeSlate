using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Calculates the queries of a workbook with the engine's own evaluator of M, and makes tables of what they give as Excel
/// does (measured with a query of each kind, XlsxCheck make 46).
/// </summary>
sealed class MashupEvaluator : IQueryEvaluator
{
    public async ValueTask<SourceTable> Evaluate(Workbook workbook, string query, CancellationToken cancel) =>
        await Evaluate(workbook, query, new MashupAnswers(Refreshing.IsWaiting), t => new SourceTable(t.Columns, t.Rows.ToList()) { Result = t.Result }, cancel).ConfigureAwait(true);

    /// <summary>Evaluates a query, and makes something of its table.</summary>
    /// <param name="answers">What sources answered to other queries of the refresh.</param>
    /// <param name="take">Reads what it wants of the rows, which are worked out only then; done again as often as an answer of a source was missing.</param>
    public static Task<T> Evaluate<T>(Workbook workbook, string query, MashupAnswers answers, Func<SourceTable, T> take, CancellationToken cancel) =>
        Run(workbook, answers, engine => take(Table(query, engine.ValueOf(query))), cancel);

    /// <summary>
    /// Does something with an engine that knows the queries of a workbook. An error of a formula is said as Excel says it:
    /// [Expression.Error] The name 'x' wasn't recognized.
    /// </summary>
    public static async Task<T> Run<T>(Workbook workbook, MashupAnswers answers, Func<MashupEngine, T> work, CancellationToken cancel)
    {
        try
        {
            // Each query is a run of its own, as in Excel: two that use a third evaluate it twice.
            return await answers.Run(workbook.Queries.Host, engine =>
            {
                if (workbook.Queries.Current is { } queries)
                    engine.Load(queries.Section);
                return work(engine);
            }, cancel).ConfigureAwait(true);
        }
        catch (MException error)
        {
            throw new InvalidOperationException($"[{error.Reason}] {error.Message}", error);
        }
    }

    /// <summary>
    /// A value as a table (measured): a table as it is; a list one column of its items, of any type whatever the list says of
    /// them; any other value a column with this one value, both named like the query; a record the columns Name and Value. A
    /// function, bytes and a type give no column a sheet can show.
    /// </summary>
    static SourceTable Table(string query, MValue value)
    {
        var result = value.Kind switch { MKind.Null => QueryResult.Null, _ when Enum.TryParse<QueryResult>(value.Kind.ToString(), out var named) => named, _ => QueryResult.Other };
        switch (value)
        {
            case MTable table:
                var types = table.Layout.Row.Fields.Select(f => f.Type).ToArray();
                return new SourceTable([.. types.Select((t, i) => new SourceColumn(table.Columns[i], TypeOf(t)) { Code = CodeOf(t) })], Rows(table, types)) { Result = result };
            case MList list:
                return new SourceTable([new(query)], Rows(list)) { Result = result };
            case MRecord record:
                return new SourceTable([new("Name", SourceType.Text), new("Value")], Enumerable.Range(0, record.Count).Select(i => new[] { record.Names[i], Cell(record[i], MType.Any) })) { Result = result };
            default:
                var type = value.IsNull ? MType.Any : MType.OfKind(value.Kind);
                return new SourceTable([new(query, TypeOf(type)) { Code = CodeOf(type) }], TypeOf(type) == SourceType.Hidden ? [] : [[Cell(value, type)]]) { Result = result };
        }
    }

    static IEnumerable<object?[]> Rows(MTable table, MType[] types)
    {
        // What no cell shows is not worked out.
        var shown = types.Select(t => TypeOf(t) != SourceType.Hidden).ToArray();
        using var rows = table.Rows.GetEnumerator();
        while (rows.MoveNext())
        {
            object?[] cells;
            try
            {
                cells = Cells(rows.Current);
            }
            catch (MashupMissing)
            {
                Ahead.Look(rows, row => Cells(row));
                throw;
            }
            yield return cells;
        }

        object?[] Cells(MRecord row)
        {
            var cells = new object?[types.Length];
            for (var i = 0; i < cells.Length; i++)
            {
                if (shown[i])
                    cells[i] = Cell(row[i], types[i]);
            }
            return cells;
        }
    }

    static IEnumerable<object?[]> Rows(MList list)
    {
        foreach (var item in list.Items)
            yield return [Cell(item, MType.Any)];
    }

    /// <summary>
    /// A value for a cell of a column. A column of a type takes its own values alone, another is an error like one in the
    /// value's place: 5 in a column of texts, a date in one of dates and times, 1.5 in one of whole numbers, 300 in one of
    /// bytes, 1e300 in one of percentages (all measured; null is taken everywhere). In a column of any type lists, tables and
    /// the like stand as [List].
    /// </summary>
    static object? Cell(MReference cell, MType type)
    {
        MValue value;
        try
        {
            value = cell.Value;
        }
        catch (MException error) when (!error.EndsRun)
        {
            return new SourceError($"[{error.Reason}] {error.Message}");
        }
        if (value.IsNull)
            return null;
        if (!type.Accepts(value) || value is MNumber some && !Holds(type.Name, some))
            return new SourceError($"The value {value} does not fit its column.");
        return value switch
        {
            MLogical logical => logical.IsTrue,
            MNumber number => number.Double,
            MText text => text.Text,
            MDate date => date.Date,
            MTime time => time.SinceMidnight,
            MDateTime moment => moment.Moment,
            MDateTimeZone moment => moment.Moment,
            MDuration duration => duration.Length,
            _ => $"[{value.Kind}]",
        };
    }

    /// <summary>Whether a type of numbers can hold one, by the name it has in M; the types without one hold all.</summary>
    static bool Holds(string? type, MNumber number)
    {
        var (from, to) = type switch
        {
            "Byte.Type" => (byte.MinValue, byte.MaxValue),
            "Int8.Type" => (sbyte.MinValue, sbyte.MaxValue),
            "Int16.Type" => (short.MinValue, short.MaxValue),
            "Int32.Type" => (int.MinValue, int.MaxValue),
            "Int64.Type" => (long.MinValue, long.MaxValue),
            _ => (0L, 0L),
        };
        return to != 0 ? number.TryWhole(out var whole) && whole >= from && whole <= to : type is not ("Decimal.Type" or "Percentage.Type" or "Currency.Type") || number.TryDecimal(out _);
    }

    static SourceType TypeOf(MType type) => type.Base switch
    {
        MTypeBase.None or MTypeBase.AnyNonNull => SourceType.Any,
        MTypeBase.Logical => SourceType.Logical,
        MTypeBase.Number => type.Name switch
        {
            "Int64.Type" or "Int32.Type" or "Int16.Type" or "Int8.Type" or "Byte.Type" => SourceType.WholeNumber,
            "Currency.Type" => SourceType.Currency,
            "Decimal.Type" or "Percentage.Type" => SourceType.Decimal,
            _ => SourceType.Number,
        },
        MTypeBase.Time => SourceType.Time,
        MTypeBase.Date => SourceType.Date,
        MTypeBase.DateTime => SourceType.DateTime,
        MTypeBase.DateTimeZone => SourceType.DateTimeZone,
        MTypeBase.Duration => SourceType.Duration,
        MTypeBase.Text => SourceType.Text,
        _ => SourceType.Hidden,
    };

    /// <summary>The number a query's notes have for a type of numbers that is not the usual one of its kind (measured with a column of each).</summary>
    static byte? CodeOf(MType type) => type.Name switch
    {
        "Int32.Type" or "Int8.Type" => 0x02,
        "Int16.Type" => 0x0C,
        "Byte.Type" => 0x0D,
        "Single.Type" => 0x0E,
        _ => null,
    };
}
