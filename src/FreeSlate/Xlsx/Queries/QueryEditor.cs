using System.Globalization;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Writes the steps of a query as Excel's query editor does it for a click: each command of its ribbon is a method that puts
/// a step behind the one that is chosen, with the name Excel gives it in the workbook's language ("Changed Type",
/// "Geänderter Typ"; "Changed Type1" where that is taken) and the formula as Excel writes it. The steps behind work on the new
/// one, which is the chosen one from then on.
/// </summary>
/// <remarks>
/// Many commands look at the table first, as the user of the editor does: what columns there are, whether they hold texts, into
/// how many parts a text falls. They take <see cref="Table"/> where it was fetched, else they evaluate the step and wait for it.
/// A program that must not wait calls <see cref="LookAsync"/> before each command, and shows what it gives. What sources
/// answered is kept as long as the editor is used, until <see cref="Refresh"/>. A step that cannot be evaluated is
/// written to all the same, as far as the command names all it needs.
/// </remarks>
/// <example><code>
/// var editor = query.Edit();
/// editor.PromoteHeaders();
/// editor.Filter("Count", StepCondition.Greater(5));
/// editor.GroupBy(["Name"], StepAggregate.Sum("Total", "Count"));
/// </code></example>
public sealed partial class QueryEditor
{
    internal QueryEditor(Query query, QueryStep? step)
    {
        Query = query;
        Step = step;
    }

    string? chosen;
    PreviewAnswers answers = new();
    (string Query, string? Step, QueryPreview Preview)? seen;

    /// <summary>The query.</summary>
    public Query Query { get; }

    /// <summary>The step the next command works on and stands behind: the last one unless another is chosen; null in a query that has no steps yet, whose formula becomes the first.</summary>
    /// <exception cref="ArgumentException">The step is one of another query.</exception>
    public QueryStep? Step
    {
        get => (chosen == null ? null : Query.Steps[chosen]) ?? (Query.Steps is { Count: > 0 } steps ? steps[^1] : null);
        set
        {
            if (value != null && !Query.Steps.Contains(value))
                throw new ArgumentException($"The query {Query.Name} has no step {value.Name}.", nameof(value));
            chosen = value?.Name;
        }
    }

    /// <summary>What the chosen step gives, where it was looked at since the query changed; null where not.</summary>
    public QueryPreview? Table => seen is { } last && last.Query == Query.Formula && last.Step == Step?.Name ? last.Preview : null;

    /// <summary>Evaluates the chosen step and gives its first rows, for the next command and to be shown.</summary>
    public async Task<QueryPreview> LookAsync(PreviewOptions? options = null, CancellationToken cancel = default)
    {
        var (step, formula) = (Step, Query.Formula);
        options = (options ?? new()) with { Answers = options?.Answers ?? answers };
        var preview = await (step == null ? Query.PreviewAsync(options, cancel) : step.PreviewAsync(options, cancel)).ConfigureAwait(true);
        seen = (formula, step?.Name, preview);
        return preview;
    }

    /// <summary>Does what <see cref="LookAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public QueryPreview Look(PreviewOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => LookAsync(options, cancel));

    /// <summary>Forgets what the sources answered: they are asked anew ("Refresh Preview").</summary>
    public void Refresh() => (answers, seen) = (new(), null);

    // --- What the commands are made with ------------------------------------------------------------------------------

    bool IsGerman => Query.Workbook.Culture.Language.Name == "de";

    /// <summary>The word of the workbook's language: German, else English.</summary>
    string Word(string english, string german) => IsGerman ? german : english;

    /// <summary>The region by which steps turn texts into values and back.</summary>
    string Region => MWriter.TextText(Query.Workbook.Queries.Region);

    /// <summary>Puts a step behind the chosen one, and chooses it.</summary>
    /// <param name="name">Its name, which gets a number where it is taken.</param>
    /// <param name="formula">Makes its formula of the name of the step before.</param>
    QueryStep Write(string name, Func<string, string> formula)
    {
        var query = Query.Formula;
        var said = SectionText.Read(query) ?? throw new InvalidOperationException($"The formula of the query {Query.Name} cannot be read.");
        var before = Step?.Name;
        if (before == null)
        {
            // What the query was becomes its first step.
            before = Word("Source", "Quelle");
            said = MashupFormula.Parse($"let\r\n    {before} = {said.Text}{(MashupLexer.EndsInComment(said.Text) ? "\r\n" : "")}\r\nin\r\n    {before}");
        }
        name = Free(name, said);
        var step = formula(MashupNames.Text(before));
        Query.Steps.Change(said, f => f.AddStep(name, step, before));
        chosen = name;
        return Query.Steps[name]!;
    }

    /// <summary>The name with the first number that makes it one no step has, and nothing else the formula uses.</summary>
    static string Free(string name, MashupFormula formula)
    {
        var taken = formula.Steps.Select(s => s.Name).Concat(formula.OuterNames).ToHashSet(StringComparer.Ordinal);
        var free = name;
        for (var n = 1; taken.Contains(free); n++)
            free = name + n.ToString(CultureInfo.InvariantCulture);
        return free;
    }

    /// <summary>
    /// The call the chosen step is, where the editor's command made it and one more of its kind goes into it: two columns
    /// renamed one after the other are one step.
    /// </summary>
    /// <param name="name">The name such steps have, with or without a number.</param>
    /// <param name="function">The function they call.</param>
    /// <param name="count">With how many arguments.</param>
    (MashupFormula Formula, CallExpression Call)? Joined(string name, string function, int count)
    {
        if (Step is not { } step || !step.Name.StartsWith(name, StringComparison.Ordinal) || step.Name.AsSpan(name.Length).ContainsAnyExceptInRange('0', '9')
            || SectionText.Read(step.Formula) is not { Root: CallExpression call } formula || call.Function is not NameExpression called || called.Name != function || call.Arguments.Count != count)
            return null;
        return (formula, call);
    }

    /// <summary>The name of a column and what stands beside it: {"Name", type text}; null for anything else.</summary>
    static (string Column, MashupExpression Other)? Pair(ListItemNode item) =>
        item is { To: null, Value: ListExpression { Items: [{ To: null, Value: LiteralExpression { Value: MText name } }, { To: null, Value: var other }] } } ? (name.Text, other) : null;

    /// <summary>Gives the chosen step another formula.</summary>
    QueryStep Rewrite(MashupFormula formula)
    {
        var step = Step!;
        step.Formula = formula.Text;
        return step;
    }

    static string Quoted(string text) => MWriter.TextText(text);

    static string ListOf(IEnumerable<string> names) => "{" + string.Join(", ", names.Select(Quoted)) + "}";

    static string Field(string column) => "[" + MashupNames.FieldText(column) + "]";

    static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);

    // --- What the commands know of the table ----------------------------------------------------------------------------

    /// <summary>The columns of the chosen step; null where it cannot be evaluated or is no table.</summary>
    IReadOnlyList<PreviewColumn>? Columns
    {
        get
        {
            try
            {
                return (Table ?? Look()) is { Kind: QueryResult.Table, Error: null } table ? table.Columns : null;
            }
            catch (InvalidOperationException)
            {
                // A source that takes its time where nobody can wait, a query with another evaluator's words.
                return null;
            }
        }
    }

    /// <summary>The columns, where the command cannot do without.</summary>
    IReadOnlyList<PreviewColumn> Needed => Columns ?? throw new InvalidOperationException(
        $"The command needs the columns of the step {Step?.Name ?? Query.Name}. {Table?.Error?.ToString() ?? (Table != null ? "It gives no table." : "Where nothing can wait for its sources, LookAsync fetches them before.")}");

    /// <summary>Refuses columns the table has not, none and one that is named twice.</summary>
    IReadOnlyList<string> Checked(IReadOnlyList<string> columns)
    {
        ArgumentNullException.ThrowIfNull(columns);
        if (columns.Count == 0)
            throw new InvalidOperationException("The command needs a column.");
        if (columns.Distinct(StringComparer.Ordinal).Count() < columns.Count)
            throw new InvalidOperationException("A column is named twice.");
        if (Columns is { } known && columns.FirstOrDefault(c => known.All(k => k.Name != c)) is { } missing)
            throw new InvalidOperationException($"The step {Step?.Name ?? Query.Name} has no column {missing}.");
        return columns;
    }

    string Checked(string column) => Checked([column])[0];

    /// <summary>A column by its name; null where nothing is known of the table.</summary>
    PreviewColumn? Known(string column) => Columns?.FirstOrDefault(c => c.Name == column);

    /// <summary>What the values of a column are, as far as is known.</summary>
    SourceType TypeOf(string column) => Known(column)?.Type ?? SourceType.Any;

    /// <summary>Whether a column holds texts, or nothing is known of it.</summary>
    bool HoldsTexts(string column) => Known(column) is not { } known || known.Type == SourceType.Text;

    /// <summary>A name for a new column: with a number where the table has one of the name ("Index.1").</summary>
    string NewColumn(string name)
    {
        var free = name;
        for (var n = 1; Columns?.Any(c => c.Name == free) == true; n++)
            free = $"{name}.{Number(n)}";
        return free;
    }

    /// <summary>The type the language writes for one of the editor's.</summary>
    internal static string TypeText(QueryColumnType type) => type switch
    {
        QueryColumnType.Any => "type any",
        QueryColumnType.Text => "type text",
        QueryColumnType.Number => "type number",
        QueryColumnType.WholeNumber => "Int64.Type",
        QueryColumnType.Currency => "Currency.Type",
        QueryColumnType.Percentage => "Percentage.Type",
        QueryColumnType.Logical => "type logical",
        QueryColumnType.Date => "type date",
        QueryColumnType.DateTime => "type datetime",
        QueryColumnType.DateTimeZone => "type datetimezone",
        QueryColumnType.Time => "type time",
        QueryColumnType.Duration => "type duration",
        QueryColumnType.Binary => "type binary",
        _ => throw new ArgumentOutOfRangeException(nameof(type)),
    };

    /// <summary>The type of the values of a column as the editor writes it for a new one: type nullable number.</summary>
    internal static string NullableText(PreviewColumn? column) => column == null || column.TypeText == "any" ? "type any" : (column.TypeText.EndsWith(".Type", StringComparison.Ordinal) ? "type nullable number" : column.TypeText.StartsWith("nullable ", StringComparison.Ordinal) ? "type " + column.TypeText : "type nullable " + column.TypeText);

    // --- Steps as a whole ------------------------------------------------------------------------------------------------

    /// <summary>Takes the chosen step and all behind it out of the query ("Delete Until End"); the one before it is chosen then.</summary>
    /// <exception cref="InvalidOperationException">It is the first step.</exception>
    public void DeleteUntilEnd()
    {
        var step = Step ?? throw new InvalidOperationException("The query has no steps.");
        var index = step.Index;
        if (index == 0)
            throw new InvalidOperationException("The first step stays: without it the query has none.");
        var formula = SectionText.Read(Query.Formula)!;
        var let = (LetExpression)formula.Root;
        var (before, last) = (let.Steps[index - 1], let.Steps[^1]);
        // The result first, which stands behind.
        var text = formula.Text;
        text = text[..before.End] + text[last.End..let.Result.Start] + MashupNames.Text(before.Name.Name) + text[let.Result.End..];
        Query.Formula = MashupFormula.Parse(text).Text;
        chosen = before.Name.Name;
    }

    /// <summary>
    /// Makes a query of the steps before the chosen one, from which this query goes on ("Extract Previous").
    /// </summary>
    /// <param name="name">The name of the new query.</param>
    /// <exception cref="InvalidOperationException">There is no step before it, steps behind use one of these, or there is a query of the name.</exception>
    public Query ExtractPrevious(string name)
    {
        var step = Step ?? throw new InvalidOperationException("The query has no steps.");
        var index = step.Index;
        if (index == 0)
            throw new InvalidOperationException("There is no step before the first.");
        var formula = SectionText.Read(Query.Formula)!;
        var let = (LetExpression)formula.Root;
        var (text, before) = (formula.Text, let.Steps[index - 1]);
        var source = Word("Source", "Quelle");
        var rest = MashupFormula.Parse($"let\r\n    {MashupNames.Text(before.Name.Name)} = {MashupNames.Text(name)}," + text[before.End..].TrimStart(','));
        var gone = let.Steps.Take(index - 1).Select(s => s.Name.Name).ToHashSet(StringComparer.Ordinal);
        if (rest.OuterNames.FirstOrDefault(gone.Contains) is { } used)
            throw new InvalidOperationException($"The step {used} is used by steps that would stay.");
        if (before.Name.Name != source && rest.Steps.All(s => s.Name != source))
            rest.RenameStep(before.Name.Name, source);
        var first = Query.Workbook.Queries.Add(name, MashupFormula.Parse($"{text[..before.End]}\r\nin\r\n    {MashupNames.Text(before.Name.Name)}").Text);
        Query.Formula = rest.Text;
        return first;
    }

    /// <summary>
    /// A step that leads into a cell: the table, list, record or value there, as a click on it does. It is called like the
    /// column, or like the row where the table tells its rows apart by a name.
    /// </summary>
    /// <param name="row">The row among those of <see cref="Table"/>, from 0.</param>
    /// <param name="column">The name of the column.</param>
    public QueryStep DrillInto(int row, string column)
    {
        _ = Checked(column);
        var table = Table ?? Look();
        var place = table.Columns.TakeWhile(c => c.Name != column).Count();
        var link = table.Link(row, place)[table.Formula.Length..];
        return Write(table.Key.Count > 0 ? string.Join("_", table.Key.Select(k => table.Rows[row][k].Text)) : column, input => input + link);
    }

    /// <summary>A step that leads to an item of a list, called like the step before it.</summary>
    public QueryStep DrillInto(int item)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(item);
        return Write(Step?.Name ?? Word("Source", "Quelle"), input => $"{input}{{{Number(item)}}}");
    }

    /// <summary>Makes a table of a list, a record or a single value ("To Table").</summary>
    /// <exception cref="InvalidOperationException">The step gives a table already, or cannot be evaluated.</exception>
    public QueryStep ConvertToTable()
    {
        var kind = (Table ?? Look()).Kind;
        return Write(Word("Converted to Table", "In Tabelle konvertiert"), kind switch
        {
            QueryResult.List => input => $"Table.FromList({input}, Splitter.SplitByNothing(), null, null, ExtraValues.Error)",
            QueryResult.Record => input => $"Record.ToTable({input})",
            QueryResult.Table => throw new InvalidOperationException("The step gives a table already."),
            QueryResult.Error => throw new InvalidOperationException($"The step cannot be evaluated: {Table!.Error}"),
            _ => input => $"#table(1, {{{{{input}}}}})",
        });
    }

    /// <summary>A step with a formula of the program's own, as the button beside the formula bar adds it.</summary>
    /// <param name="formula">The formula; it may use the steps before it. Null for the name of the step before, to be changed later.</param>
    /// <exception cref="InvalidOperationException">The text is no expression.</exception>
    public QueryStep AddStep(string? formula = null) => Write(Word("Custom", "Benutzerdefiniert"), input => formula ?? input);
}
