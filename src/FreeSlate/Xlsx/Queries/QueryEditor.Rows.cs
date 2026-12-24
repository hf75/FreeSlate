using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

// The commands for columns as a whole, headers, types and rows.
public sealed partial class QueryEditor
{
    // --- Columns -----------------------------------------------------------------------------------------------------------

    /// <summary>Keeps some columns, in the order they are named ("Choose Columns").</summary>
    public QueryStep ChooseColumns(params string[] columns) => RemoveOtherColumns(columns);

    /// <summary>Takes columns out ("Remove Columns").</summary>
    public QueryStep RemoveColumns(params string[] columns)
    {
        var names = ListOf(Checked(columns));
        return Write(Word("Removed Columns", "Entfernte Spalten"), input => $"Table.RemoveColumns({input},{names})");
    }

    /// <summary>Takes all columns out but some ("Remove Other Columns").</summary>
    public QueryStep RemoveOtherColumns(params string[] columns)
    {
        var names = ListOf(Checked(columns));
        return Write(Word("Removed Other Columns", "Andere entfernte Spalten"), input => $"Table.SelectColumns({input},{names})");
    }

    /// <summary>Gives a column another name. One more right behind goes into the same step.</summary>
    /// <exception cref="InvalidOperationException">The table has no such column, or one of the new name.</exception>
    public QueryStep RenameColumn(string column, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        _ = Checked(column);
        if (column != name && Known(name) != null)
            throw new InvalidOperationException($"The table has a column {name}.");
        var word = Word("Renamed Columns", "Umbenannte Spalten");
        var pair = $"{{{Quoted(column)}, {Quoted(name)}}}";
        if (Joined(word, "Table.RenameColumns", 2) is { Call.Arguments: [_, ListExpression { Items: [.., var last] }] } made)
        {
            made.Formula.Replace(last, $"{made.Formula.TextOf(last)}, {pair}");
            return Rewrite(made.Formula);
        }
        return Write(word, input => $"Table.RenameColumns({input},{{{pair}}})");
    }

    /// <summary>Puts columns beside each other to another place ("Move").</summary>
    /// <param name="place">The place of the first of them among the columns then, from 0.</param>
    /// <param name="columns">The columns.</param>
    public QueryStep MoveColumns(int place, params string[] columns)
    {
        var all = Needed.Select(c => c.Name).ToList();
        _ = Checked(columns);
        ArgumentOutOfRangeException.ThrowIfNegative(place);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(place, all.Count - columns.Length);
        all.RemoveAll(columns.Contains);
        all.InsertRange(place, columns);
        var names = ListOf(all);
        var word = Word("Reordered Columns", "Neu angeordnete Spalten");
        if (Joined(word, "Table.ReorderColumns", 2) is { } made)
        {
            made.Formula.Replace(made.Call.Arguments[1], names);
            return Rewrite(made.Formula);
        }
        return Write(word, input => $"Table.ReorderColumns({input},{names})");
    }

    /// <summary>Copies a column ("Duplicate Column"); the copy stands at the end.</summary>
    /// <param name="name">The name of the copy; null for "Name - Copy".</param>
    public QueryStep DuplicateColumn(string column, string? name = null)
    {
        _ = Checked(column);
        name ??= NewColumn(column + Word(" - Copy", " - Kopie"));
        return Write(Word("Duplicated Column", "Duplizierte Spalte"), input => $"Table.DuplicateColumn({input}, {Quoted(column)}, {Quoted(name)})");
    }

    // --- Headers and types ---------------------------------------------------------------------------------------------------

    /// <summary>Makes the first row the names of the columns ("Use First Row as Headers").</summary>
    /// <param name="detectTypes">Whether a step with the types follows, as in Excel unless the user turned it off.</param>
    /// <returns>The last step written.</returns>
    public QueryStep PromoteHeaders(bool detectTypes = true)
    {
        var step = Write(Word("Promoted Headers", "Höher gestufte Header"), input => $"Table.PromoteHeaders({input}, [PromoteAllScalars=true])");
        return detectTypes && Columns != null && Detected([]) is { Count: > 0 } types ? Typed(types) : step;
    }

    /// <summary>Makes the names of the columns the first row ("Use Headers as First Row").</summary>
    public QueryStep DemoteHeaders() => Write(Word("Demoted Headers", "Tiefer gestufte Header"), input => $"Table.DemoteHeaders({input})");

    /// <summary>Gives columns a type; values that do not fit become errors ("Data Type"). One more right behind goes into the same step.</summary>
    public QueryStep ChangeType(QueryColumnType type, params string[] columns)
    {
        var text = TypeText(type);
        return Typed([.. Checked(columns).Select(c => (c, text))]);
    }

    QueryStep Typed(IReadOnlyList<(string Column, string Type)> types)
    {
        var word = Word("Changed Type", "Geänderter Typ");
        if (Joined(word, "Table.TransformColumnTypes", 2) is { Call.Arguments: [_, ListExpression { Items: { Count: > 0 } pairs }] } made && pairs.All(p => Pair(p) != null))
        {
            // A column that has a type there gets the new one.
            var named = pairs.Select(p => (Pair(p)!.Value.Column, Type: made.Formula.TextOf(Pair(p)!.Value.Other))).ToList();
            foreach (var (column, type) in types)
            {
                var at = named.FindIndex(n => n.Column == column);
                if (at >= 0)
                    named[at] = (column, type);
                else
                    named.Add((column, type));
            }
            made.Formula.Replace(made.Call.Arguments[1], Pairs(named));
            return Rewrite(made.Formula);
        }
        return Write(word, input => $"Table.TransformColumnTypes({input},{Pairs(types)})");

        static string Pairs(IEnumerable<(string Column, string Type)> types) => "{" + string.Join(", ", types.Select(t => $"{{{Quoted(t.Column)}, {t.Type}}}")) + "}";
    }

    /// <summary>Gives columns a type, reading texts as a region writes them ("Using Locale").</summary>
    /// <param name="type">The type.</param>
    /// <param name="region">The region: "en-US".</param>
    /// <param name="columns">The columns.</param>
    /// <exception cref="InvalidOperationException">There is no such region.</exception>
    public QueryStep ChangeTypeWithLocale(QueryColumnType type, string region, params string[] columns)
    {
        ArgumentNullException.ThrowIfNull(region);
        if (MCulture.Find(region) == null)
            throw new InvalidOperationException($"There is no region {region}.");
        var named = string.Join('-', region.Split('-', '_').Select((p, i) => i == 0 ? p.ToLowerInvariant() : p.Length == 4 ? char.ToUpperInvariant(p[0]) + p[1..].ToLowerInvariant() : p.ToUpperInvariant()));
        var pairs = string.Join(", ", Checked(columns).Select(c => $"{{{Quoted(c)}, {TypeText(type)}}}"));
        return Write(Word("Changed Type with Locale", "Geänderter Typ mit Gebietsschema"), input => $"Table.TransformColumnTypes({input}, {{{pairs}}}, {Quoted(named)})");
    }

    /// <summary>
    /// Gives columns the types their first 200 rows have ("Detect Data Type"): texts that all are numbers, dates, times or
    /// logical values become these, and a column of whole numbers one of these.
    /// </summary>
    /// <param name="columns">The columns; none for all.</param>
    /// <exception cref="InvalidOperationException">The step cannot be evaluated.</exception>
    public QueryStep DetectTypes(params string[] columns)
    {
        _ = Needed;
        if (columns.Length > 0)
            _ = Checked(columns);
        var types = Detected(columns);
        return types.Count > 0 ? Typed(types) : throw new InvalidOperationException("No column holds values a type could be told from.");
    }

    /// <summary>Adds a step with the types the values show, where there are any.</summary>
    internal void AddTypes()
    {
        if (Detected([]) is { Count: > 0 } types)
            Typed(types);
    }

    // --- Rows --------------------------------------------------------------------------------------------------------------------

    /// <summary>Keeps the first rows ("Keep Top Rows").</summary>
    public QueryStep KeepTopRows(int count) => Counted(count, Word("Kept First Rows", "Beibehaltene erste Zeilen"), (input, n) => $"Table.FirstN({input},{n})");

    /// <summary>Keeps the last rows ("Keep Bottom Rows").</summary>
    public QueryStep KeepBottomRows(int count) => Counted(count, Word("Kept Last Rows", "Beibehaltene letzte Zeilen"), (input, n) => $"Table.LastN({input}, {n})");

    /// <summary>Keeps some rows ("Keep Range of Rows").</summary>
    /// <param name="first">The first of them, from 1 as in the editor.</param>
    /// <param name="count">How many.</param>
    public QueryStep KeepRange(int first, int count)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(first, 1);
        return Counted(count, Word("Kept Range of Rows", "Beibehaltener Zeilenbereich"), (input, n) => $"Table.Range({input},{Number(first - 1)},{n})");
    }

    /// <summary>Takes out the first rows ("Remove Top Rows").</summary>
    public QueryStep RemoveTopRows(int count) => Counted(count, Word("Removed Top Rows", "Entfernte oberste Zeilen"), (input, n) => $"Table.Skip({input},{n})");

    /// <summary>Takes out the last rows ("Remove Bottom Rows").</summary>
    public QueryStep RemoveBottomRows(int count) => Counted(count, Word("Removed Bottom Rows", "Entfernte untere Zeilen"), (input, n) => $"Table.RemoveLastN({input},{n})");

    /// <summary>Takes out rows by a pattern ("Remove Alternate Rows").</summary>
    /// <param name="first">The first row to go, from 1.</param>
    /// <param name="remove">How many go each time.</param>
    /// <param name="keep">How many stay then.</param>
    public QueryStep RemoveAlternateRows(int first, int remove, int keep)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(first, 1);
        ArgumentOutOfRangeException.ThrowIfNegative(keep);
        return Counted(remove, Word("Removed Alternate Rows", "Entfernte alternative Zeilen"), (input, n) => $"Table.AlternateRows({input},{Number(first - 1)},{n},{Number(keep)})");
    }

    QueryStep Counted(int count, string name, Func<string, string, string> formula)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        return Write(name, input => formula(input, Number(count)));
    }

    /// <summary>Keeps one of the rows that have the same values ("Remove Duplicates").</summary>
    /// <param name="columns">The columns whose values count; none for all.</param>
    public QueryStep RemoveDuplicates(params string[] columns) => Of(columns, Word("Removed Duplicates", "Entfernte Duplikate"), "Table.Distinct");

    /// <summary>Keeps the rows whose values are there more than once ("Keep Duplicates").</summary>
    /// <param name="columns">The columns whose values count; none for all.</param>
    public QueryStep KeepDuplicates(params string[] columns)
    {
        var names = ListOf(columns.Length > 0 ? Checked(columns) : [.. Needed.Select(c => c.Name)]);
        return Write(Word("Kept Duplicates", "Beibehaltene Duplikate"), input =>
            $"let columnNames = {names}, addCount = Table.Group({input}, columnNames, {{{{\"Count\", Table.RowCount, type number}}}}), selectDuplicates = Table.SelectRows(addCount, each [Count] > 1), " +
            $"removeCount = Table.RemoveColumns(selectDuplicates, \"Count\") in Table.Join({input}, columnNames, removeCount, columnNames, JoinKind.Inner)");
    }

    /// <summary>Takes out the rows with an error ("Remove Errors").</summary>
    /// <param name="columns">The columns to look at; none for all.</param>
    public QueryStep RemoveErrors(params string[] columns) => Of(columns, Word("Removed Errors", "Entfernte Fehler"), "Table.RemoveRowsWithErrors");

    /// <summary>Keeps the rows with an error ("Keep Errors").</summary>
    /// <param name="columns">The columns to look at; none for all.</param>
    public QueryStep KeepErrors(params string[] columns) => Of(columns, Word("Kept Errors", "Beibehaltene Fehler"), "Table.SelectRowsWithErrors");

    QueryStep Of(string[] columns, string name, string function)
    {
        var names = columns.Length == 0 ? "" : ", " + ListOf(Checked(columns));
        return Write(name, input => $"{function}({input}{names})");
    }

    /// <summary>Takes out the rows in which nothing stands ("Remove Blank Rows").</summary>
    public QueryStep RemoveBlankRows() => Write(Word("Removed Blank Rows", "Entfernte leere Zeilen"),
        input => $"Table.SelectRows({input}, each not List.IsEmpty(List.RemoveMatchingItems(Record.FieldValues(_), {{\"\", null}})))");

    /// <summary>Keeps the rows whose column has one of some values, as the marks in the list of a column's filter do.</summary>
    public QueryStep FilterValues(string column, params StepValue[] values) => Filter(column, "=", "or", values);

    /// <summary>Takes out the rows whose column has one of some values.</summary>
    public QueryStep FilterOutValues(string column, params StepValue[] values) => Filter(column, "<>", "and", values);

    QueryStep Filter(string column, string sign, string word, StepValue[] values)
    {
        _ = Checked(column);
        ArgumentNullException.ThrowIfNull(values);
        if (values.Length == 0)
            throw new InvalidOperationException("The filter needs a value.");
        var type = TypeOf(column);
        return Selected(column, "(" + string.Join($" {word} ", values.Select(v => $"{Field(column)} {sign} {v.In(type)}")) + ")");
    }

    /// <summary>Keeps the rows whose column meets a condition ("Text Filters", "Number Filters", "Date Filters").</summary>
    public QueryStep Filter(string column, StepCondition condition)
    {
        _ = Checked(column);
        ArgumentNullException.ThrowIfNull(condition);
        var text = condition.Of(Field(column), TypeOf(column));
        if (condition.Extreme is { } extreme)
            return Write(Filtered, input => $"Table.SelectRows({input}, let {extreme.Name} = {extreme.Function}({input}{Field(column)}) in each {text})");
        return Selected(column, text);
    }

    /// <summary>Takes out the rows whose column is empty ("Remove Empty").</summary>
    public QueryStep RemoveEmpty(string column) => Filter(column, StepCondition.IsNotEmpty);

    string Filtered => Word("Filtered Rows", "Gefilterte Zeilen");

    /// <summary>Writes a filter; that of another column right behind one goes into the same step, each in brackets then.</summary>
    QueryStep Selected(string column, string condition)
    {
        if (Joined(Filtered, "Table.SelectRows", 2) is { Call.Arguments: [_, EachExpression each] } made
            && !each.Body.All.Any(n => n is FieldExpression field && field.Field.Name == column || n is LetExpression))
        {
            var before = made.Formula.TextOf(each.Body);
            made.Formula.Replace(each.Body, $"{Bracketed(each.Body, before)} and {(condition[0] == '(' ? condition : $"({condition})")}");
            return Rewrite(made.Formula);
        }
        return Write(Filtered, input => $"Table.SelectRows({input}, each {condition})");

        // A row of conditions in brackets, joined by and, takes one more without brackets around all.
        static string Bracketed(MashupExpression body, string text)
        {
            var left = body;
            while (left is BinaryExpression { Operator: MashupOperator.And, Right: ParenthesizedExpression } both)
                left = both.Left;
            return left is ParenthesizedExpression ? text : $"({text})";
        }
    }

    /// <summary>Sorts the rows by columns, the first counting most ("Sort Ascending", "Sort Descending"). One more right behind goes into the same step as the next to count.</summary>
    /// <exception cref="InvalidOperationException">The table has no such column.</exception>
    public QueryStep Sort(params (string Column, bool Descending)[] by)
    {
        ArgumentNullException.ThrowIfNull(by);
        _ = Checked([.. by.Select(k => k.Column)]);
        var word = Word("Sorted Rows", "Sortierte Zeilen");
        if (Joined(word, "Table.Sort", 2) is { Call.Arguments: [_, ListExpression { Items: { Count: > 0 } keys }] } made && keys.All(k => Pair(k)?.Other is NameExpression))
        {
            var kept = keys.Where(k => by.All(b => b.Column != Pair(k)!.Value.Column)).Select(k => made.Formula.TextOf(k));
            made.Formula.Replace(made.Call.Arguments[1], "{" + string.Join(", ", kept.Concat(by.Select(Key))) + "}");
            return Rewrite(made.Formula);
        }
        return Write(word, input => $"Table.Sort({input},{{{string.Join(", ", by.Select(Key))}}})");

        static string Key((string Column, bool Descending) by) => $"{{{Quoted(by.Column)}, Order.{(by.Descending ? "Descending" : "Ascending")}}}";
    }

    /// <summary>Sorts the rows by one column.</summary>
    public QueryStep Sort(string column, bool descending = false) => Sort((column, descending));

    /// <summary>Rows become columns and columns rows ("Transpose"); the names of the columns go.</summary>
    public QueryStep Transpose() => Write(Word("Transposed Table", "Transponierte Tabelle"), input => $"Table.Transpose({input})");

    /// <summary>The last row first ("Reverse Rows").</summary>
    public QueryStep ReverseRows() => Write(Word("Reversed Rows", "Umgekehrte Zeilen"), input => $"Table.ReverseRows({input})");

    /// <summary>The number of rows in place of the table ("Count Rows").</summary>
    public QueryStep CountRows() => Write(Word("Counted Rows", "Gezählte Zeilen"), input => $"Table.RowCount({input})");

    /// <summary>Gives empty cells the value of the one above ("Fill", "Down").</summary>
    public QueryStep FillDown(params string[] columns)
    {
        var names = ListOf(Checked(columns));
        return Write(Word("Filled Down", "Nach unten gefüllt"), input => $"Table.FillDown({input},{names})");
    }

    /// <summary>Gives empty cells the value of the one beneath ("Fill", "Up").</summary>
    public QueryStep FillUp(params string[] columns)
    {
        var names = ListOf(Checked(columns));
        return Write(Word("Filled Up", "Nach oben gefüllt"), input => $"Table.FillUp({input},{names})");
    }

    /// <summary>Puts a value in the place of another ("Replace Values"): within texts, or of a whole cell in columns that hold no texts and where it is asked for.</summary>
    /// <param name="from">What is looked for.</param>
    /// <param name="to">What takes its place.</param>
    /// <param name="wholeCells">Whether a text must be all of a cell ("Match entire cell contents").</param>
    /// <param name="columns">The columns.</param>
    public QueryStep ReplaceValues(StepValue from, StepValue to, bool wholeCells, params string[] columns)
    {
        var names = Checked(columns);
        var type = TypeOf(names[0]);
        var isPart = !wholeCells && from.IsText && to.IsText && names.All(HoldsTexts);
        return Write(Word("Replaced Value", "Ersetzter Wert"), input => $"Table.ReplaceValue({input},{from.In(type)},{to.In(type)},Replacer.{(isPart ? "ReplaceText" : "ReplaceValue")},{ListOf(names)})");
    }

    /// <summary>Puts a value in the place of another in some columns.</summary>
    public QueryStep ReplaceValues(StepValue from, StepValue to, params string[] columns) => ReplaceValues(from, to, false, columns);

    /// <summary>Puts a value in the place of errors ("Replace Errors").</summary>
    public QueryStep ReplaceErrors(StepValue to, params string[] columns)
    {
        var pairs = string.Join(", ", Checked(columns).Select(c => $"{{{Quoted(c)}, {to.In(TypeOf(c))}}}"));
        return Write(Word("Replaced Errors", "Ersetzte Fehler"), input => $"Table.ReplaceErrorValues({input}, {{{pairs}}})");
    }
}
