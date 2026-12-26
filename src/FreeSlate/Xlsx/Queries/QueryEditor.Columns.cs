using System.Globalization;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>At which places a text is split.</summary>
public enum SplitAt
{
    /// <summary>At each delimiter, or repeatedly after a number of characters.</summary>
    Each,
    /// <summary>Once, seen from the left.</summary>
    First,
    /// <summary>Once, seen from the right.</summary>
    Last,
}

/// <summary>Between which characters a text is split.</summary>
public enum CharacterChange
{
    LowercaseToUppercase,
    UppercaseToLowercase,
    DigitToNonDigit,
    NonDigitToDigit,
}

/// <summary>What is worked out of a column: of all of it (<see cref="QueryEditor.Calculate"/>), of the rows of a group, or of those that meet in a cell of a pivoted table.</summary>
public enum ColumnStatistic
{
    Sum,
    Minimum,
    Maximum,
    Median,
    Average,
    StandardDeviation,
    /// <summary>How many values there are, empty cells not counted.</summary>
    Count,
    /// <summary>How many different values there are, empty cells not counted.</summary>
    DistinctCount,
}

/// <summary>Which rows a merge keeps, as the query editor asks it.</summary>
public enum MergeKind
{
    /// <summary>All of the first table, those that match of the second.</summary>
    LeftOuter,
    RightOuter,
    FullOuter,
    /// <summary>Those that match alone.</summary>
    Inner,
    /// <summary>Those of the first that match none of the second.</summary>
    LeftAnti,
    RightAnti,
}

/// <summary>A new column of a grouped table ("Group By").</summary>
public sealed class StepAggregate
{
    StepAggregate(string name, string? column, Func<PreviewColumn?, IReadOnlyList<PreviewColumn>?, string> of) => (Name, Column, this.of) = (name, column, of);

    readonly Func<PreviewColumn?, IReadOnlyList<PreviewColumn>?, string> of;

    /// <summary>The name of the new column.</summary>
    public string Name { get; }

    /// <summary>The column it is worked out of; null for one of whole rows.</summary>
    public string? Column { get; }

    internal string Of(PreviewColumn? column, IReadOnlyList<PreviewColumn>? all) => of(column, all);

    static StepAggregate Made(string name, string column, string function, bool keepsType)
    {
        ArgumentException.ThrowIfNullOrEmpty(column);
        return new(name, column, (known, _) => $"each {function}([{MashupNames.FieldText(column)}]), {(keepsType ? QueryEditor.NullableText(known) : "type nullable number")}");
    }

    public static StepAggregate Sum(string name, string column) => Made(name, column, "List.Sum", false);
    public static StepAggregate Average(string name, string column) => Made(name, column, "List.Average", false);
    public static StepAggregate Median(string name, string column) => Made(name, column, "List.Median", false);
    public static StepAggregate Minimum(string name, string column) => Made(name, column, "List.Min", true);
    public static StepAggregate Maximum(string name, string column) => Made(name, column, "List.Max", true);

    /// <summary>How many rows a group has ("Count Rows").</summary>
    public static StepAggregate CountRows(string name) => new(name, null, (_, _) => "each Table.RowCount(_), Int64.Type");

    /// <summary>How many different rows a group has ("Count Distinct Rows").</summary>
    public static StepAggregate CountDistinctRows(string name) => new(name, null, (_, _) => "each Table.RowCount(Table.Distinct(_)), Int64.Type");

    /// <summary>A table with the rows of the group ("All Rows").</summary>
    public static StepAggregate AllRows(string name) => new(name, null, (_, all) => "each _, type table" + (all == null ? "" : " [" + string.Join(", ", all.Select(c =>
        $"{MashupNames.FieldText(c.Name)}={(c.TypeText.StartsWith("nullable ", StringComparison.Ordinal) || c.TypeText == "any" ? c.TypeText : c.TypeText.EndsWith(".Type", StringComparison.Ordinal) ? "nullable number" : "nullable " + c.TypeText)}")) + "]"));
}

// The commands that split, merge, group and turn columns, and those that bring other queries in.
/// <summary>How alike texts have to be that count as the same ("Fuzzy matching options").</summary>
public sealed class FuzzyMatching
{
    /// <summary>How alike, from 0 to 1; null for 0.8, which the functions take by themselves.</summary>
    public double? Threshold { get; init => field = value is null or >= 0 and <= 1 ? value : throw new ArgumentOutOfRangeException(nameof(value)); }

    /// <summary>Whether capitals and small letters are the same.</summary>
    public bool IgnoresCase { get; init; } = true;

    /// <summary>Whether words that stand apart are found where they are written together ("Match by combining text parts").</summary>
    public bool CombinesParts { get; init; } = true;

    /// <summary>How many rows of the other table a row gets at most; null for all. Only for merging.</summary>
    public int? MostMatches { get; init; }

    /// <summary>A query with the columns From and To: words that stand for others.</summary>
    public Query? Replacements { get; init; }

    /// <summary>The name of a column that tells how alike they are; null for none.</summary>
    public string? SimilarityColumn { get; init; }

    internal string Said(Func<Query, string?> named)
    {
        var said = new List<string> { $"IgnoreCase={(IgnoresCase ? "true" : "false")}", $"IgnoreSpace={(CombinesParts ? "true" : "false")}" };
        if (MostMatches is { } most)
            said.Add("NumberOfMatches=" + most.ToString(CultureInfo.InvariantCulture));
        if (SimilarityColumn != null)
            said.Add("SimilarityColumnName=" + MWriter.TextText(SimilarityColumn));
        if (Threshold is { } threshold)
            said.Add("Threshold=" + threshold.ToString(CultureInfo.InvariantCulture));
        if (Replacements != null)
            said.Add("TransformationTable=" + (named(Replacements) ?? throw new InvalidOperationException("A query cannot say itself which words stand for others.")));
        return $"[{string.Join(", ", said)}]";
    }
}

public sealed partial class QueryEditor
{
    // --- Splitting -----------------------------------------------------------------------------------------------------------

    /// <summary>
    /// Splits a column of texts at a delimiter ("Split Column", "By Delimiter") into as many columns as the rows of the preview
    /// need, called "Name.1", "Name.2" and so on; the types of the new ones follow in a step of their own.
    /// </summary>
    /// <param name="column">The column.</param>
    /// <param name="delimiter">The delimiter; a tab is "\t".</param>
    /// <param name="at">At which of them.</param>
    /// <param name="parts">How many columns; null for as many as are needed.</param>
    /// <param name="detectTypes">Whether a step with the types follows, as in Excel unless the user turned it off.</param>
    public QueryStep SplitByDelimiter(string column, string delimiter, SplitAt at = SplitAt.Each, int? parts = null, bool detectTypes = true)
    {
        ArgumentException.ThrowIfNullOrEmpty(delimiter);
        var splitter = at == SplitAt.Each ? $"Splitter.SplitTextByDelimiter({Quoted(delimiter)}, QuoteStyle.Csv)" : $"Splitter.SplitTextByEachDelimiter({{{Quoted(delimiter)}}}, QuoteStyle.Csv, {(at == SplitAt.Last ? "true" : "false")})";
        return Split(column, Word("Split Column by Delimiter", "Spalte nach Trennzeichen teilen"), splitter, parts ?? (at == SplitAt.Each ? null : 2), detectTypes);
    }

    /// <summary>Splits a column of texts at a delimiter into rows: each part gets a row, and the other columns are repeated ("Advanced options", "Split into Rows").</summary>
    public QueryStep SplitIntoRows(string column, string delimiter, bool detectTypes = true)
    {
        ArgumentException.ThrowIfNullOrEmpty(delimiter);
        _ = Checked(column);
        var name = Quoted(column);
        var step = Write(Word("Split Column by Delimiter", "Spalte nach Trennzeichen teilen"), input =>
            $"Table.ExpandListColumn(Table.TransformColumns({TextsIn(input, column)}, {{{{{name}, Splitter.SplitTextByDelimiter({Quoted(delimiter)}, QuoteStyle.Csv), let itemType = (type nullable text) meta [Serialized.Text = true] in type {{itemType}}}}}}), {name})");
        return detectTypes && Columns != null && Detected([column]) is { Count: > 0 } types ? Typed(types) : step;
    }

    /// <summary>Splits a column of texts after a number of characters ("By Number of Characters").</summary>
    public QueryStep SplitByCharacters(string column, int count, SplitAt at = SplitAt.Each, bool detectTypes = true)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1);
        var splitter = at == SplitAt.Each ? $"Splitter.SplitTextByRepeatedLengths({Number(count)})" : $"Splitter.SplitTextByPositions({{0, {Number(count)}}}, {(at == SplitAt.Last ? "true" : "false")})";
        return Split(column, Word("Split Column by Position", "Spalte nach Position teilen"), splitter, at == SplitAt.Each ? null : 2, detectTypes);
    }

    /// <summary>Splits a column of texts at positions ("By Positions"): each is where a part begins, the first mostly 0.</summary>
    public QueryStep SplitByPositions(string column, params int[] positions)
    {
        ArgumentNullException.ThrowIfNull(positions);
        if (positions.Length == 0 || positions[0] < 0 || positions.Zip(positions.Skip(1)).Any(p => p.Second <= p.First))
            throw new InvalidOperationException("The positions rise from 0 on.");
        return Split(column, Word("Split Column by Positions", "Spalte nach Positionen teilen"), $"Splitter.SplitTextByPositions({{{string.Join(", ", positions.Select(Number))}}})", positions.Length, true);
    }

    /// <summary>Splits a column of texts where one sort of characters follows another ("By Lowercase to Uppercase", "By Digit to Non-Digit").</summary>
    public QueryStep SplitByCharacterChange(string column, CharacterChange change, bool detectTypes = true)
    {
        const string Digits = "{\"0\"..\"9\"}", Others = "(c) => not List.Contains({\"0\"..\"9\"}, c)", Lower = "{\"a\"..\"z\"}", Upper = "{\"A\"..\"Z\"}";
        var (before, after) = change switch
        {
            CharacterChange.LowercaseToUppercase => (Lower, Upper),
            CharacterChange.UppercaseToLowercase => (Upper, Lower),
            CharacterChange.DigitToNonDigit => (Digits, Others),
            CharacterChange.NonDigitToDigit => (Others, Digits),
            _ => throw new ArgumentOutOfRangeException(nameof(change)),
        };
        return Split(column, Word("Split Column by Character Transition", "Spalte nach Zeichenübergang teilen"), $"Splitter.SplitTextByCharacterTransition({before}, {after})", null, detectTypes);
    }

    QueryStep Split(string column, string word, string splitter, int? parts, bool detectTypes)
    {
        _ = Checked(column);
        if (parts is < 1 or > 16_384)
            throw new ArgumentOutOfRangeException(nameof(parts));
        // As many parts as the longest text of the rows that were looked at has.
        parts ??= Math.Clamp(Asked(input => $"List.Max({{1}} & List.Transform(Table.FirstN({TextsIn(input, column)}, 1000)[{MashupNames.FieldText(column)}], each if _ = null then 1 else List.Count(({splitter})(_))))") is { Value: double count } ? (int)count
            : throw new InvalidOperationException($"How many parts the texts of {column} have cannot be told: {Table?.Error?.ToString() ?? "a value among them is no text."}"), 1, 16_384);
        List<string> names = [];
        for (var i = 1; i <= parts; i++)
            names.Add($"{column}.{Number(i)}");
        var step = Write(word, input => $"Table.SplitColumn({TextsIn(input, column)}, {Quoted(column)}, {splitter}, {ListOf(names)})");
        return detectTypes && Columns != null && Detected(names) is { Count: > 0 } types ? Typed(types) : step;
    }

    /// <summary>The table with a column turned into texts where it holds none: the editor writes that into the step.</summary>
    string TextsIn(string input, params IReadOnlyList<string> columns)
    {
        var others = columns.Where(c => !HoldsTexts(c)).ToList();
        return others.Count == 0 ? input : $"Table.TransformColumnTypes({input}, {{{string.Join(", ", others.Select(c => $"{{{Quoted(c)}, type text}}"))}}}, {Region})";
    }

    /// <summary>What an expression over the chosen step gives, as a single value; null where it ends in an error.</summary>
    PreviewCell? Asked(Func<string, string> expression)
    {
        var step = Step;
        try
        {
            return Refreshing.Wait(() => Previewing.Look(Query, step?.Name, expression(step == null ? "Source" : MashupNames.Text(step.Name)), new() { Answers = answers, Profile = PreviewProfile.None }, default)).Value;
        }
        catch (InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>The texts an expression over the chosen step gives in a list; none where it ends in an error.</summary>
    List<string> Listed(Func<string, string> expression)
    {
        var step = Step;
        try
        {
            return [.. Refreshing.Wait(() => Previewing.Look(Query, step?.Name, expression(step == null ? "Source" : MashupNames.Text(step.Name)), new() { Answers = answers, Profile = PreviewProfile.None, Rows = 16_384 }, default)).Rows
                .Select(r => r[0]).Where(c => c.Kind == QueryResult.Text).Select(c => c.Text)];
        }
        catch (InvalidOperationException)
        {
            return [];
        }
    }

    // --- Merging columns -------------------------------------------------------------------------------------------------------

    /// <summary>Makes one column of several, their texts parted by a delimiter ("Merge Columns" of "Transform").</summary>
    /// <param name="columns">The columns, in the order of their parts.</param>
    /// <param name="delimiter">What stands between; empty for nothing.</param>
    /// <param name="name">The name of the new column; null for "Merged".</param>
    public QueryStep MergeColumns(IReadOnlyList<string> columns, string delimiter = "", string? name = null)
    {
        var names = Checked(columns);
        ArgumentNullException.ThrowIfNull(delimiter);
        name ??= Word("Merged", "Zusammengeführt");
        return Write(Word("Merged Columns", "Zusammengeführte Spalten"), input => $"Table.CombineColumns({TextsIn(input, names)},{ListOf(names)},Combiner.CombineTextByDelimiter({Quoted(delimiter)}, QuoteStyle.None),{Quoted(name)})");
    }

    /// <summary>Adds a column with the texts of several, parted by a delimiter ("Merge Columns" of "Add Column").</summary>
    public QueryStep AddMergedColumn(IReadOnlyList<string> columns, string delimiter = "", string? name = null)
    {
        var parts = string.Join(", ", Checked(columns).Select(c => HoldsTexts(c) ? Field(c) : $"Text.From({Field(c)}, {Region})"));
        ArgumentNullException.ThrowIfNull(delimiter);
        name = NewColumn(name ?? Word("Merged", "Zusammengeführt"));
        return Write(Word("Inserted Merged Column", "Zusammengeführte Spalte eingefügt"), input => $"Table.AddColumn({input}, {Quoted(name)}, each Text.Combine({{{parts}}}, {Quoted(delimiter)}), type text)");
    }

    // --- Groups and turned tables ------------------------------------------------------------------------------------------------

    /// <summary>Makes one row of all that have the same values ("Group By").</summary>
    /// <param name="keys">The columns whose values make a group.</param>
    /// <param name="aggregates">The new columns.</param>
    public QueryStep GroupBy(IReadOnlyList<string> keys, params StepAggregate[] aggregates) => Grouped(keys, null, aggregates);

    /// <summary>The same for values that are only alike ("Use fuzzy grouping").</summary>
    /// <param name="keys">The columns whose values make a group.</param>
    /// <param name="fuzzy">How alike they have to be.</param>
    /// <param name="aggregates">The new columns.</param>
    public QueryStep GroupBy(IReadOnlyList<string> keys, FuzzyMatching fuzzy, params StepAggregate[] aggregates)
    {
        ArgumentNullException.ThrowIfNull(fuzzy);
        return Grouped(keys, fuzzy, aggregates);
    }

    QueryStep Grouped(IReadOnlyList<string> keys, FuzzyMatching? fuzzy, StepAggregate[] aggregates)
    {
        ArgumentNullException.ThrowIfNull(aggregates);
        var names = ListOf(keys.Count == 0 ? keys : Checked(keys));
        if (aggregates.Length == 0)
            throw new InvalidOperationException("A grouped table needs a column of what is worked out.");
        if (keys.Concat(aggregates.Select(a => a.Name)).GroupBy(n => n).FirstOrDefault(g => g.Count() > 1) is { } twice)
            throw new InvalidOperationException($"Two columns would be called {twice.Key}.");
        foreach (var aggregate in aggregates)
            _ = aggregate.Column == null ? null : Checked(aggregate.Column);
        var all = Columns;
        var made = string.Join(", ", aggregates.Select(a => $"{{{Quoted(a.Name)}, {a.Of(a.Column == null ? null : Known(a.Column), all)}}}"));
        return Write(Word("Grouped Rows", "Gruppierte Zeilen"), input => fuzzy == null ? $"Table.Group({input}, {names}, {{{made}}})" : $"Table.FuzzyGroup({input}, {names}, {{{made}}}, {fuzzy.Said(Named)})");
    }

    /// <summary>Adds a column in which texts that are alike are one of them ("Cluster values").</summary>
    /// <param name="column">The column with the texts.</param>
    /// <param name="fuzzy">How alike they have to be; null for what the dialog begins with.</param>
    /// <param name="name">The name of the new column.</param>
    public QueryStep AddClusterColumn(string column, FuzzyMatching? fuzzy = null, string? name = null)
    {
        var known = Checked(column);
        name = NewColumn(name ?? Word("Cluster", "Cluster"));
        return Write(Word("Clustered Values", "Gruppierte Werte"), input => $"Table.AddFuzzyClusterColumn({input}, {Quoted(known)}, {Quoted(name)}, {(fuzzy ?? new()).Said(Named)})");
    }

    /// <summary>Makes a column of each value of a column ("Pivot Column").</summary>
    /// <param name="column">The column whose values become names.</param>
    /// <param name="values">The column whose values go beneath them.</param>
    /// <param name="statistic">What becomes of several values in one cell; null for "Don't aggregate", where several are an error.</param>
    public QueryStep Pivot(string column, string values, ColumnStatistic? statistic = null)
    {
        _ = Checked([column, values]);
        var function = statistic == null ? "" : ", " + FunctionOf(statistic.Value, true);
        return Write(Word("Pivoted Column", "Pivotierte Spalte"), input => $"Table.Pivot({TextsIn(input, column)}, List.Distinct({TextsIn(input, column)}{Field(column)}), {Quoted(column)}, {Quoted(values)}{function})");
    }

    /// <summary>
    /// Makes rows of columns ("Unpivot Columns"): a column with their names and one with their values. The step names the columns that
    /// stay, so that a new one of the source is unpivoted as well.
    /// </summary>
    public QueryStep UnpivotColumns(params string[] columns)
    {
        var gone = Checked(columns);
        return Unpivoted(Word("Unpivoted Columns", "Entpivotierte Spalten"), "Table.UnpivotOtherColumns", [.. Needed.Select(c => c.Name).Except(gone)]);
    }

    /// <summary>Makes rows of all columns but some ("Unpivot Other Columns").</summary>
    public QueryStep UnpivotOtherColumns(params string[] columns) => Unpivoted(Word("Unpivoted Other Columns", "Entpivotierte andere Spalten"), "Table.UnpivotOtherColumns", Checked(columns));

    /// <summary>Makes rows of some columns, and of these alone when the source gets others ("Unpivot Only Selected Columns").</summary>
    public QueryStep UnpivotOnlySelectedColumns(params string[] columns) =>
        Unpivoted(Word("Unpivoted Only Selected Columns", "Nur ausgewählte entpivotierte Spalten"), "Table.Unpivot", Checked(columns));

    QueryStep Unpivoted(string name, string function, IReadOnlyList<string> columns) =>
        Write(name, input => $"{function}({input}, {ListOf(columns)}, {Quoted(Word("Attribute", "Attribut"))}, {Quoted(Word("Value", "Wert"))})");

    static string FunctionOf(ColumnStatistic statistic, bool isPivot) => statistic switch
    {
        ColumnStatistic.Sum => "List.Sum",
        ColumnStatistic.Minimum => "List.Min",
        ColumnStatistic.Maximum => "List.Max",
        ColumnStatistic.Median => "List.Median",
        ColumnStatistic.Average => "List.Average",
        ColumnStatistic.Count => "List.NonNullCount",
        ColumnStatistic.StandardDeviation when !isPivot => "List.StandardDeviation",
        _ => throw new InvalidOperationException($"A pivoted table has no {statistic}."),
    };

    /// <summary>One value of a column in place of the table ("Statistics" of "Transform").</summary>
    public QueryStep Calculate(ColumnStatistic statistic, string column)
    {
        _ = Checked(column);
        var isMoment = TypeOf(column) is SourceType.Date or SourceType.DateTime or SourceType.DateTimeZone;
        var name = statistic switch
        {
            ColumnStatistic.Sum => Word("Calculated Sum", "Berechnete Summe"),
            ColumnStatistic.Minimum => isMoment ? Word("Calculated Earliest", "Berechneter frühester Wert") : Word("Calculated Minimum", "Berechnetes Minimum"),
            ColumnStatistic.Maximum => isMoment ? Word("Calculated Latest", "Berechneter spätester Wert") : Word("Calculated Maximum", "Berechnetes Maximum"),
            ColumnStatistic.Median => Word("Calculated Median", "Berechneter Median"),
            ColumnStatistic.Average => Word("Calculated Average", "Berechneter Mittelwert"),
            ColumnStatistic.StandardDeviation => Word("Calculated Standard Deviation", "Berechnete Standardabweichung"),
            ColumnStatistic.Count => Word("Calculated Count", "Berechnete Anzahl"),
            ColumnStatistic.DistinctCount => Word("Calculated Distinct Count", "Berechnete diskrete Anzahl"),
            _ => throw new ArgumentOutOfRangeException(nameof(statistic)),
        };
        return Write(name, input => statistic == ColumnStatistic.DistinctCount ? $"List.NonNullCount(List.Distinct({input}{Field(column)}))" : $"{FunctionOf(statistic, false)}({input}{Field(column)})");
    }

    // --- New columns -----------------------------------------------------------------------------------------------------------------

    /// <summary>Adds a column that numbers the rows ("Index Column").</summary>
    /// <param name="from">The first number.</param>
    /// <param name="by">By how much the next is greater.</param>
    /// <param name="name">Its name; null for "Index".</param>
    public QueryStep AddIndexColumn(long from = 0, long by = 1, string? name = null)
    {
        name = NewColumn(name ?? "Index");
        return Write(Word("Added Index", "Hinzugefügter Index"), input => string.Create(System.Globalization.CultureInfo.InvariantCulture, $"Table.AddIndexColumn({input}, {Quoted(name)}, {from}, {by}, Int64.Type)"));
    }

    /// <summary>Adds a column with a formula ("Custom Column").</summary>
    /// <param name="name">Its name.</param>
    /// <param name="formula">The formula for a row, whose columns stand in brackets: [Price] * [Count].</param>
    /// <param name="type">The type of its values; null for none, as Excel writes it.</param>
    /// <exception cref="InvalidOperationException">The text is no expression, or there is a column of the name.</exception>
    public QueryStep AddCustomColumn(string name, string formula, QueryColumnType? type = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(formula);
        if (Known(name) != null)
            throw new InvalidOperationException($"The table has a column {name}.");
        if (MashupLexer.EndsInComment(formula))
            formula += "\r\n";
        var after = type == null ? "" : ", " + TypeText(type.Value);
        return Write(Word("Added Custom", "Hinzugefügte benutzerdefinierte Spalte"), input => $"Table.AddColumn({input}, {Quoted(name)}, each {formula}{after})");
    }

    /// <summary>Adds a column whose value goes by conditions, the first that is met counting ("Conditional Column").</summary>
    /// <param name="name">Its name.</param>
    /// <param name="rules">The columns looked at, the conditions and the values; <see cref="FieldOf"/> gives that of another column.</param>
    /// <param name="otherwise">The value where none is met.</param>
    public QueryStep AddConditionalColumn(string name, IReadOnlyList<(string Column, StepCondition If, StepValue Then)> rules, StepValue otherwise = default)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentNullException.ThrowIfNull(rules);
        if (rules.Count == 0)
            throw new InvalidOperationException("A conditional column needs a condition.");
        if (Known(name) != null)
            throw new InvalidOperationException($"The table has a column {name}.");
        if (rules.Any(r => r.If.Extreme != null))
            throw new InvalidOperationException("The least and the greatest value of a column are conditions of filters.");
        var text = string.Concat(rules.Select(r => $"if {r.If.Of(Field(Checked(r.Column)), TypeOf(r.Column))} then {r.Then.Text} else ")) + otherwise.Text;
        return Write(Word("Added Conditional Column", "Hinzugefügte bedingte Spalte"), input => $"Table.AddColumn({input}, {Quoted(name)}, each {text})");
    }

    /// <summary>The value of another column of the row, for conditions and conditional columns.</summary>
    public static StepValue FieldOf(string column) => StepValue.Expression(Field(column));

    /// <summary>Adds a column with what a query that is a function gives for the values of columns ("Invoke Custom Function").</summary>
    public QueryStep InvokeFunction(Query function, string? name = null, params StepValue[] arguments)
    {
        ArgumentNullException.ThrowIfNull(function);
        if (!function.IsFunction)
            throw new InvalidOperationException($"The query {function.Name} gives no function.");
        name = NewColumn(name ?? function.Name);
        return Write(Word("Invoked Custom Function", "Aufgerufene benutzerdefinierte Funktion"), input => $"Table.AddColumn({input}, {Quoted(name)}, each {MashupNames.Text(function.Name)}({string.Join(", ", arguments.Select(a => a.Text))}))");
    }

    // --- Other queries ---------------------------------------------------------------------------------------------------------------

    /// <summary>
    /// Adds a column with the rows of another query that have the same values ("Merge Queries"); <see cref="ExpandColumn"/> takes columns out of it.
    /// </summary>
    /// <param name="other">The other query; the same one is merged with itself.</param>
    /// <param name="columns">The columns of this table that are compared.</param>
    /// <param name="otherColumns">Those of the other, each with the one at its place; null for the same names.</param>
    /// <param name="kind">Which rows are kept.</param>
    /// <param name="name">The name of the new column; null for that of the query.</param>
    /// <param name="fuzzy">How alike texts have to be ("Use fuzzy matching"); null where they have to be the same.</param>
    public QueryStep MergeQuery(Query other, IReadOnlyList<string> columns, IReadOnlyList<string>? otherColumns = null, MergeKind kind = MergeKind.LeftOuter, string? name = null, FuzzyMatching? fuzzy = null)
    {
        var table = Named(other);
        var names = Checked(columns);
        otherColumns ??= names;
        if (otherColumns.Count != names.Count)
            throw new InvalidOperationException("Each column is compared with one of the other table.");
        name = NewColumn(name ?? other.Name);
        return Write(Word("Merged Queries", "Zusammengeführte Abfragen"), input =>
            $"Table.{(fuzzy == null ? "" : "Fuzzy")}NestedJoin({input}, {ListOf(names)}, {table ?? input}, {ListOf(otherColumns)}, {Quoted(name)}, JoinKind.{kind}{(fuzzy == null ? "" : ", " + fuzzy.Said(Named))})");
    }

    /// <summary>Puts the rows of other queries beneath those of the table ("Append Queries").</summary>
    public QueryStep AppendQueries(params Query[] others)
    {
        ArgumentNullException.ThrowIfNull(others);
        if (others.Length == 0)
            throw new InvalidOperationException("There is no query to append.");
        var tables = others.Select(Named).ToList();
        return Write(Word("Appended Query", "Angefügte Abfrage"), input => $"Table.Combine({{{string.Join(", ", tables.Select(t => t ?? input).Prepend(input))}}})");
    }

    /// <summary>The name of a query for a formula; null for this one, which the step before stands for.</summary>
    string? Named(Query other)
    {
        ArgumentNullException.ThrowIfNull(other);
        if (ReferenceEquals(other, Query))
            return null;
        if (!Query.Workbook.Queries.Contains(other))
            throw new InvalidOperationException($"The workbook has no query {other.Known}.");
        if (Uses(other, []))
            throw new InvalidOperationException($"The query {other.Name} uses {Query.Name} itself.");
        return MashupNames.Text(other.Name);

        bool Uses(Query query, HashSet<Query> known) => known.Add(query) && query.Uses.Any(q => ReferenceEquals(q, Query) || Uses(q, known));
    }

    // --- Tables, records and lists in cells ---------------------------------------------------------------------------------------------

    /// <summary>
    /// Makes columns of what lies in the tables or records of a column, or rows of the items of its lists ("Expand").
    /// </summary>
    /// <param name="column">The column.</param>
    /// <param name="fields">The columns or fields wanted; null for all that the rows of the preview have.</param>
    /// <param name="prefix">Whether the new names begin with that of the column ("Use original column name as prefix").</param>
    /// <exception cref="InvalidOperationException">The column holds none of these.</exception>
    public QueryStep ExpandColumn(string column, IReadOnlyList<string>? fields = null, bool prefix = true)
    {
        _ = Checked(column);
        var word = $"{Word("Expanded", "Erweiterte")} {column}";
        var place = Needed.TakeWhile(c => c.Name != column).Count();
        var kind = Table!.Rows.Select(r => r[place].Kind).FirstOrDefault(k => k is QueryResult.Table or QueryResult.Record or QueryResult.List);
        if (kind == QueryResult.Unknown)
            kind = Needed[place].Base.Base switch { MTypeBase.Table => QueryResult.Table, MTypeBase.Record => QueryResult.Record, MTypeBase.List => QueryResult.List, _ => throw new InvalidOperationException($"The column {column} holds no tables, records or lists.") };
        if (kind == QueryResult.List)
            return fields == null ? Write(word, input => $"Table.ExpandListColumn({input}, {Quoted(column)})") : throw new InvalidOperationException("The items of a list have no names.");
        var names = kind == QueryResult.Table ? "Table.ColumnNames" : "Record.FieldNames";
        var said = kind == QueryResult.Table ? "table" : "record";
        fields ??= Listed(input => $"List.Union(List.Transform(Table.FirstN({input}, 1000)[{MashupNames.FieldText(column)}], each if _ is {said} then {names}(_) else {{}}))");
        if (fields.Count == 0)
            throw new InvalidOperationException($"What lies in the column {column} has no columns.");
        var taken = prefix ? [] : Needed.Select(c => c.Name).Where(n => n != column).ToHashSet(StringComparer.Ordinal);
        var made = fields.Select(f =>
        {
            var name = prefix ? $"{column}.{f}" : f;
            for (var n = 1; !taken.Add(name); n++)
                name = $"{f}.{Number(n)}";
            return name;
        }).ToList();
        return Write(word, input => $"Table.Expand{(kind == QueryResult.Table ? "Table" : "Record")}Column({input}, {Quoted(column)}, {ListOf(fields)}, {ListOf(made)})");
    }

    /// <summary>Works something out of the columns of the tables in a column ("Expand", "Aggregate").</summary>
    /// <param name="column">The column with the tables.</param>
    /// <param name="fields">Their columns, each with what is worked out and the name of the new column (null for "Sum of Price").</param>
    public QueryStep AggregateColumn(string column, params (string Field, ColumnStatistic Statistic, string? Name)[] fields)
    {
        _ = Checked(column);
        ArgumentNullException.ThrowIfNull(fields);
        if (fields.Length == 0)
            throw new InvalidOperationException("There is nothing to work out.");
        var made = string.Join(", ", fields.Select(f => $"{{{Quoted(f.Field)}, {FunctionOf(f.Statistic, true)}, {Quoted(f.Name ?? $"{Said(f.Statistic)} {column}.{f.Field}")}}}"));
        return Write($"{Word("Aggregated", "Aggregierte")} {column}", input => $"Table.AggregateTableColumn({input}, {Quoted(column)}, {{{made}}})");

        string Said(ColumnStatistic statistic) => statistic switch
        {
            ColumnStatistic.Sum => Word("Sum of", "Summe von"),
            ColumnStatistic.Average => Word("Average of", "Mittelwert von"),
            ColumnStatistic.Minimum => Word("Minimum of", "Minimum von"),
            ColumnStatistic.Maximum => Word("Maximum of", "Maximum von"),
            ColumnStatistic.Median => Word("Median of", "Median von"),
            _ => Word("Count of", "Anzahl von"),
        };
    }

    /// <summary>Makes one text of the items of the lists in a column ("Extract Values").</summary>
    public QueryStep ExtractValues(string column, string delimiter = "")
    {
        _ = Checked(column);
        ArgumentNullException.ThrowIfNull(delimiter);
        return Write(Word("Extracted Values", "Extrahierte Werte"), input => $"Table.TransformColumns({input}, {{{Quoted(column)}, each Text.Combine(List.Transform(_, Text.From){(delimiter.Length == 0 ? "" : $", {Quoted(delimiter)}")}), type text}})");
    }
}
