using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Calculates the queries of a workbook with the engine's own evaluator of M, and makes tables of what they give as Excel
/// does (measured with a query of each kind, XlsxCheck make 46).
/// </summary>
sealed class MashupEvaluator : IQueryEvaluator
{
    public ValueTask<SourceTable> Evaluate(Workbook workbook, string query, CancellationToken cancel)
    {
        // Each query is a run of its own, as in Excel: two that use a third evaluate it twice.
        var engine = new MashupEngine(workbook.Queries.Host, cancel);
        return new(Said(() => Table(query, Names(engine, workbook)[query])));
    }

    /// <summary>What the names in the queries' formulas mean: the library, and before it the queries themselves.</summary>
    static MRecord Names(MashupEngine engine, Workbook workbook)
    {
        var values = new Dictionary<string, MReference>(StringComparer.Ordinal);
        var library = engine.Shared;
        for (var i = 0; i < library.Count; i++)
            values[library.Names[i]] = library[i];
        values["Excel.CurrentWorkbook"] = CurrentWorkbook.Function(workbook);
        MRecord? names = null;
        foreach (var query in workbook.Queries)
        {
            var formula = query.Formula;
            values[query.Known] = MDelayed.Of(() => Evaluate(engine, formula, names!));
        }
        return names = new MRecord(MKeys.Unique([.. values.Keys]), [.. values.Values]);
    }

    static MValue Evaluate(MashupEngine engine, string formula, MRecord names)
    {
        try
        {
            return engine.Evaluate(formula, names);
        }
        catch (MashupSyntaxException wrong)
        {
            // A text that is no formula, and one with a name that means nothing: Excel tells them apart by the reason.
            throw new MException(MNames.Read(formula) == null ? "Expression.SyntaxError" : "Expression.Error", wrong.Message);
        }
    }

    /// <summary>Does a piece of the evaluation. Its error is said as Excel says it: [Expression.Error] The name 'x' wasn't recognized.</summary>
    static T Said<T>(Func<T> work)
    {
        try
        {
            return work();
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
        using var rows = Said(() => table.Rows.GetEnumerator());
        while (Said(rows.MoveNext))
        {
            var row = rows.Current;
            var cells = new object?[types.Length];
            for (var i = 0; i < cells.Length; i++)
            {
                if (shown[i])
                    cells[i] = Cell(row[i], types[i]);
            }
            yield return cells;
        }
    }

    static IEnumerable<object?[]> Rows(MList list)
    {
        using var items = Said(() => list.Items.GetEnumerator());
        while (Said(items.MoveNext))
            yield return [Cell(items.Current, MType.Any)];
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
