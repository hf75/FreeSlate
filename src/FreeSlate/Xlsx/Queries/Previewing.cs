using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>Makes the previews of queries and their steps.</summary>
static class Previewing
{
    /// <summary>The step a formula without steps becomes when another is added.</summary>
    const string First = "Source";

    /// <summary>A preview of what a query gives.</summary>
    public static Task<QueryPreview> Look(Query query, PreviewOptions? options, CancellationToken cancel)
    {
        var (step, shown) = (default(string), First);
        if (SectionText.Read(query.Formula) is { Steps.Count: > 0 } formula)
        {
            var result = ((LetExpression)formula.Root).Result;
            step = result is NameExpression name && formula.Steps.Any(s => s.Name == name.Name) ? name.Name : null;
            // What a click leads into stands behind it.
            shown = result is NameExpression or CallExpression or FieldExpression or ItemExpression or ParenthesizedExpression ? formula.Result : $"({formula.Result})";
        }
        return Look(query, step, shown, options, cancel);
    }

    /// <summary>A preview of an expression over the steps of a query.</summary>
    /// <param name="query">The query.</param>
    /// <param name="step">The step the expression is; null where it is none.</param>
    /// <param name="shown">The expression.</param>
    /// <param name="options">What the preview is to show.</param>
    /// <param name="cancel">Ends the evaluation.</param>
    public static async Task<QueryPreview> Look(Query query, string? step, string shown, PreviewOptions? options, CancellationToken cancel)
    {
        var (book, given) = (query.Workbook, options ?? new());
        var text = query.Formula;
        var made = new QueryPreview { Query = query, Step = step, Formula = shown, Time = book.Clock?.Invoke() ?? DateTime.Now };
        QueryPreview Failed(MException error) => made.With(QueryResult.Error, ErrorOf(error));
        try
        {
            text = Written(MashupFormula.Parse(text), step, shown);
        }
        catch (MashupSyntaxException wrong)
        {
            return made.With(QueryResult.Error, new PreviewError("Expression.SyntaxError", wrong.Message));
        }
        var waits = Refreshing.IsWaiting;
        try
        {
            return await MashupEvaluator.Run(book, given.Answers?.Of(waits) ?? new MashupAnswers(waits), engine =>
            {
                MValue value;
                try
                {
                    value = engine.Evaluate(text);
                }
                catch (MashupSyntaxException wrong)
                {
                    return Failed(Errors.Of(wrong));
                }
                catch (MException error)
                {
                    return Failed(error);
                }
                return new Reading(engine, given, made).Of(value);
            }, cancel).ConfigureAwait(true);
        }
        catch (InvalidOperationException refused) when (refused.InnerException is MException error)
        {
            return Failed(error);
        }
    }

    /// <summary>
    /// The formula that gives an expression over the steps of another. What follows the step that is shown is left out: an
    /// error in it, a name nobody knows, is none of the steps before it.
    /// </summary>
    static string Written(MashupFormula formula, string? step, string shown)
    {
        if (formula.Root is not LetExpression { Steps.Count: > 0 } let)
            return $"let {First} = {formula.Text}\nin {shown}";
        if (step != null && let.Steps.FirstOrDefault(s => s.Name.Name == step) is { } last)
        {
            var cut = MashupFormula.Parse($"{formula.Text[let.Start..last.End]}\nin {shown}");
            var left = let.Steps.Where(s => s.Start > last.Start).Select(s => s.Name.Name).ToHashSet(StringComparer.Ordinal);
            // Steps may be written in any order, and use one that stands behind them.
            if (!cut.OuterNames.Any(left.Contains))
                return cut.Text;
        }
        formula.Result = shown;
        return formula.Text;
    }

    public static PreviewError ErrorOf(MException error) => new(error.Reason, error.Message, error.Detail switch
    {
        MNull => "",
        MText text => text.Text,
        MRecord record => string.Join("\n", record.Names.Select((n, i) => $"{n}={(record[i] is MText said ? said.Text : record[i] is MValue plain ? MWriter.Short(plain) : "…")}")),
        var other => MWriter.Short(other),
    });

    /// <summary>What a value is, in the word for results of queries.</summary>
    public static QueryResult KindOf(MValue value) => value.Kind == MKind.Null ? QueryResult.Null : Enum.TryParse<QueryResult>(value.Kind.ToString(), out var named) ? named : QueryResult.Other;

    static QueryPreview With(this QueryPreview preview, QueryResult kind, PreviewError? error = null, PreviewCell? value = null) =>
        new() { Query = preview.Query, Step = preview.Step, Formula = preview.Formula, Time = preview.Time, Kind = kind, Error = error, Value = value };

    /// <summary>Goes through the rows of a value, as many as are wanted.</summary>
    sealed class Reading(MashupEngine engine, PreviewOptions options, QueryPreview preview)
    {
        public QueryPreview Of(MValue value)
        {
            var kind = KindOf(value);
            switch (value)
            {
                case MTable table:
                    var types = table.Layout.Row.Fields.Select(f => f.Type).ToArray();
                    var key = table.Layout.Keys.FirstOrDefault(k => k.IsPrimary)?.Columns.Select(c => table.Columns.IndexOf(c)).ToArray() ?? [];
                    return Table(kind, [.. table.Columns], types, table.Rows.Select(r => Enumerable.Range(0, types.Length).Select(i => r[i]).ToArray()), key.Contains(-1) ? [] : key);
                case MList list:
                    return Table(kind, ["List"], [value.Type is MListType { Item: var item } ? item : MType.Any], list.Items.Select(i => new[] { i }), []);
                case MRecord record:
                    return Table(kind, ["Name", "Value"], [MType.Text, MType.Any], Enumerable.Range(0, record.Count).Select(i => new[] { MText.Of(record.Names[i]), record[i] }), []);
                case MBinary binary:
                    // Whether there are any, a missing file say, shows only when they are read.
                    try
                    {
                        _ = binary.Bytes;
                    }
                    catch (MException error)
                    {
                        return preview.With(QueryResult.Error, ErrorOf(error));
                    }
                    return preview.With(kind, value: Shown(value, value.Type));
                default:
                    return preview.With(kind, value: value switch
                    {
                        MFunction function => new PreviewCell { Kind = kind, Text = MWriter.TypeText(function.Signature) },
                        MType type => new PreviewCell { Kind = kind, Text = MWriter.TypeText(type) },
                        _ => Cell(value, value.Type, false).Cell,
                    });
            }
        }

        QueryPreview Table(QueryResult kind, string[] names, MType[] types, IEnumerable<MReference[]> rows, int[] key)
        {
            var shown = new List<PreviewCell[]>();
            var profiles = options.Profile == PreviewProfile.None ? [] : Array.ConvertAll(types, t => new Profiling(this, t));
            PreviewError? error = null;
            var (count, more) = (0L, false);
            using (var all = rows.GetEnumerator())
            {
                while (true)
                {
                    engine.Cancellation.ThrowIfCancellationRequested();
                    try
                    {
                        if (!all.MoveNext())
                            break;
                    }
                    catch (MException wrong)
                    {
                        // The rows that came are shown, and what went wrong with the next.
                        if (more = shown.Count >= options.Rows && options.Profile != PreviewProfile.AllRows)
                            break;
                        error = ErrorOf(wrong);
                        break;
                    }
                    if (more = shown.Count >= options.Rows)
                    {
                        if (options.Profile != PreviewProfile.AllRows)
                            break;
                    }
                    try
                    {
                        Take(all.Current);
                    }
                    catch (MashupMissing)
                    {
                        Ahead.Look(all, row =>
                        {
                            foreach (var cell in row)
                                _ = cell.Value;
                        });
                        throw;
                    }
                    count++;
                }
            }
            return new QueryPreview
            {
                Query = preview.Query, Step = preview.Step, Formula = preview.Formula, Time = preview.Time, Kind = kind, Error = error, Key = key, Rows = shown, HasMore = more || count > shown.Count,
                Count = error == null && (!more || options.Profile == PreviewProfile.AllRows) ? count : null,
                Columns = [.. types.Select((t, i) => new PreviewColumn(names[i], MashupEvaluator.TypeOf(t), MWriter.TypeText(t)) { Base = t, Profile = profiles.Length == 0 ? null : profiles[i].Made(options.FrequentValues) })],
            };

            void Take(MReference[] row)
            {
                var seen = new (MValue? Value, PreviewCell? Cell)[row.Length];
                var isShown = shown.Count < options.Rows;
                for (var i = 0; i < row.Length; i++)
                    seen[i] = isShown ? Cell(row[i], types[i], Array.IndexOf(key, i) >= 0) : (ValueOf(row[i], out _), null);
                if (isShown)
                    shown.Add(Array.ConvertAll(seen, s => s.Cell!));
                for (var i = 0; i < profiles.Length; i++)
                    profiles[i].Add(seen[i].Value);
            }
        }

        static MValue? ValueOf(MReference reference, out MException? error)
        {
            try
            {
                error = null;
                return reference.Value;
            }
            catch (MException wrong) when (!wrong.EndsRun)
            {
                error = wrong;
                return null;
            }
        }

        /// <summary>A cell with its value; no value for an error.</summary>
        /// <param name="reference">What gives the value.</param>
        /// <param name="type">The type of the column, which says how numbers are written.</param>
        /// <param name="isKey">Whether formulas find the row by it.</param>
        (MValue? Value, PreviewCell Cell) Cell(MReference reference, MType type, bool isKey)
        {
            var value = ValueOf(reference, out var error);
            return (value, value == null ? new PreviewCell { Kind = QueryResult.Error, Text = "Error", Error = ErrorOf(error!) } : Shown(value, type, isKey));
        }

        /// <summary>What the editor shows of a value: money and shares with two decimals, as the pictures of Microsoft's pages on it have them.</summary>
        public PreviewCell Shown(MValue value, MType type, bool isKey = false)
        {
            if (value.IsNull)
                return PreviewCell.Null;
            var (culture, kind) = (engine.Culture, KindOf(value));
            var (plain, text) = value switch
            {
                MLogical logical => ((object?)logical.IsTrue, logical.IsTrue ? "TRUE" : "FALSE"),
                MNumber number => (number.Double, type.Name is "Currency.Type" ? NumberWriter.Write(number, "N2", culture.Numbers) : type.Name is "Percentage.Type" ? NumberWriter.Write(number, "P2", culture.Numbers) : NumberWriter.Plain(number, culture.Numbers)),
                MText said => (said.Text, said.Text),
                MDate date => (date.Date, null),
                MTime time => (time.SinceMidnight.Ticks < TimeSpan.TicksPerDay ? TimeOnly.FromTimeSpan(time.SinceMidnight) : time.SinceMidnight, MomentWriter.Write(new DateTime(time.SinceMidnight.Ticks % TimeSpan.TicksPerDay), null, "T", culture)),
                MDateTime moment => (moment.Moment, null),
                MDateTimeZone moment => (moment.Moment, null),
                MDuration duration => (duration.Length, null),
                _ => (null, value.Kind.ToString()),
            };
            return new PreviewCell { Kind = kind, Value = plain, Text = text ?? ((MText)TextLibrary.From(value, culture)).Text, Literal = !isKey || plain == null ? null : value is MText key ? MWriter.TextText(key.Text) : MWriter.Constant(value.Bare) };
        }

        /// <summary>The measures of Table.Profile.</summary>
        public TableProfile.Measures Measures(MType type, MValue[] values) => TableProfile.Of(engine, type, MList.Of([.. values]).Typed(type));
    }

    /// <summary>Counts what lies in a column.</summary>
    sealed class Profiling(Reading reading, MType type)
    {
        readonly List<MValue> values = [];

        /// <summary>The different values, each with how often it is there and its place among them; null once there is one that is not told apart from others at a glance, as a table.</summary>
        Dictionary<MValue, (long Count, int Order)>? different = new(ValueEquality.Default);

        long count, errors, empty, emptyTexts, zeros, notNumbers;

        /// <summary>Counts one more; null for an error.</summary>
        public void Add(MValue? value)
        {
            count++;
            if (value == null)
            {
                errors++;
                return;
            }
            values.Add(value);
            switch (value)
            {
                case MNull:
                    empty++;
                    break;
                case MText { Text.Length: 0 }:
                    emptyTexts++;
                    break;
                case MNumber number when double.IsNaN(number.Double):
                    notNumbers++;
                    break;
                case MNumber { Double: 0 }:
                    zeros++;
                    break;
                case MList or MRecord or MTable or MFunction or MType or MBinary:
                    different = null;
                    break;
            }
            if (different != null)
                different[value] = different.TryGetValue(value, out var known) ? (known.Count + 1, known.Order) : (1, different.Count);
        }

        public ColumnProfile Made(int frequent)
        {
            var made = reading.Measures(type, [.. values]);
            return new ColumnProfile
            {
                Count = count, Errors = errors, Empty = empty, Distinct = different?.Count, Unique = different?.Values.Count(v => v.Count == 1),
                EmptyTexts = type.Base == MTypeBase.Text ? emptyTexts : null, Zeros = type.Base == MTypeBase.Number ? zeros : null, NotNumbers = type.Base == MTypeBase.Number ? notNumbers : null,
                Minimum = Of(made.Min), Maximum = Of(made.Max), Average = Of(made.Average), Deviation = Of(made.Deviation),
                Frequent = different == null ? [] : [.. different.OrderByDescending(d => d.Value.Count).ThenBy(d => d.Value.Order).Take(frequent).Select(d => (reading.Shown(d.Key, type), d.Value.Count))],
            };
        }

        /// <summary>A measure; none where the values cannot be compared with each other, as texts among numbers.</summary>
        PreviewCell? Of(MReference measure)
        {
            try
            {
                return measure.Value is { IsNull: false } value ? reading.Shown(value, type.Name is "Currency.Type" or "Percentage.Type" ? MType.Number : type) : null;
            }
            catch (MException error) when (!error.EndsRun)
            {
                return null;
            }
        }
    }
}
