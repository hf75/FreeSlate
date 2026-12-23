using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

// What the formulas of a model name, and other names for its tables, columns and measures.
public sealed partial class DataModel
{
    /// <summary>A formula of the model, and how to give it another text.</summary>
    /// <param name="Owner">The measure, column or table it is of.</param>
    sealed record Written(object Owner, ModelTable? Home, FormulaKind Kind, string Text, Action<string> Set);

    IEnumerable<Written> Formulas()
    {
        foreach (var table in tables)
        {
            if (table.Formula != null)
                yield return new Written(table, null, FormulaKind.Table, table.Formula, text => table.Formula = text);
            foreach (var column in table.Columns)
            {
                if (column.Formula != null)
                    yield return new Written(column, table, FormulaKind.Column, column.Formula, text => column.Formula = text);
            }
            foreach (var measure in table.Measures)
            {
                yield return new Written(measure, table, FormulaKind.Measure, measure.Formula, text => measure.Formula = text);
                if (measure.Kpi is not { } kpi)
                    continue;
                yield return new Written(measure, table, FormulaKind.Measure, kpi.Target, text => kpi.Target = text);
                yield return new Written(measure, table, FormulaKind.Measure, kpi.Status, text => kpi.Status = text);
                yield return new Written(measure, table, FormulaKind.Measure, kpi.Trend, text => kpi.Trend = text);
            }
        }
    }

    /// <summary>Each formula with the names in it; those that cannot be read have none.</summary>
    /// <param name="mentions">Only formulas in whose text the name stands somewhere are of interest; null for all.</param>
    IEnumerable<(Written Formula, Syntax Syntax, IReadOnlyList<FormulaNames.Use> Names)> WithNames(string? mentions = null)
    {
        var names = new FormulaNames(this);
        // Marks inside a name are doubled there, a quotation mark around a table's and a bracket around the others.
        string[] forms = mentions == null ? [""] : [.. new[] { mentions, mentions.Replace("'", "''", StringComparison.Ordinal), mentions.Replace("]", "]]", StringComparison.Ordinal) }.Distinct()];
        foreach (var formula in Formulas())
        {
            if (!Array.Exists(forms, f => formula.Text.Contains(f, StringComparison.OrdinalIgnoreCase)))
                continue;
            Syntax syntax;
            try
            {
                syntax = DaxParser.Formula(formula.Text);
            }
            catch (DaxException)
            {
                continue;
            }
            yield return (formula, syntax, names.In(syntax, formula.Home, formula.Kind, out _));
        }
    }

    /// <summary>
    /// What the formula of a measure, a calculated column or a calculated table names: tables, columns and measures of the model, each once. Of a
    /// key figure also what its goal, state and trend name.
    /// </summary>
    public IReadOnlyList<object> Uses(object item) =>
        [.. WithNames().Where(f => ReferenceEquals(f.Formula.Owner, item)).SelectMany(f => f.Names).Select(n => n.Item).OfType<object>().Distinct()];

    /// <summary>The measures, calculated columns and calculated tables whose formulas name a table, column or measure.</summary>
    public IReadOnlyList<object> UsedBy(object item) =>
        [.. WithNames((item as ModelTable)?.Name ?? (item as ModelColumn)?.Name ?? (item as ModelMeasure)?.Name)
            .Where(f => f.Names.Any(n => ReferenceEquals(n.Item, item))).Select(f => f.Formula.Owner).Distinct()];

    /// <summary>What each formula names, with what it is of; or all that a query needs, down to the columns: then the owner is null.</summary>
    internal IEnumerable<(object? Owner, ModelValue Text, object Item)> Needs(string? query)
    {
        var all = WithNames().SelectMany(f => f.Names.Select(n => n.Item).OfType<object>().Distinct().Select(item => (f.Formula.Owner, f.Formula.Text, Item: item))).ToList();
        if (query == null)
            return all.Select(n => ((object?)n.Owner, ModelValue.Of(n.Text), n.Item));
        var names = new FormulaNames(this).In(DaxParser.Query(query), null, FormulaKind.Any, out var error);
        if (error != null)
            throw error;
        var needed = names.Select(n => n.Item).OfType<object>().Distinct().ToList();
        for (var i = 0; i < needed.Count; i++)
            needed.AddRange(all.Where(n => ReferenceEquals(n.Owner, needed[i])).Select(n => n.Item).Except(needed).ToList());
        return needed.Select(item => ((object?)null, ModelValue.Blank, item));
    }

    /// <summary>Gives a table another name, in all formulas too; where its rows come from it is called as before.</summary>
    /// <exception cref="InvalidOperationException">
    /// There is one of the name, a formula has a variable called so, or no table can have it (<see cref="AddTable(string)"/>).
    /// </exception>
    public void Rename(ModelTable table, string name)
    {
        ArgumentNullException.ThrowIfNull(table);
        name = Named(name);
        if (this[name] is { } other && other != table)
            throw new InvalidOperationException($"The model has a table {name}.");
        if (Same(name, "Measures"))
            throw new InvalidOperationException($"A table of a data model cannot be called {name}.");
        // A variable cannot have the name of a table.
        if (WithNames(name).FirstOrDefault(f => f.Syntax.All().Any(s => s is VariableSyntax v && Same(v.Name, name))) is { Formula: { } wrong })
            throw new InvalidOperationException($"The formula of {wrong.Owner} has a variable {name}.");
        // Quotation marks that nothing but the writer asked for stay.
        var (before, after) = (DaxLexer.Table(table.Name), DaxLexer.Table(name));
        Rewrite(WithNames(table.Name), table, (use, written) => written.StartsWith('\'') && !before.StartsWith('\'') && !after.StartsWith('\'') ? $"'{after}'" : after);
        if (table.SourceKind != ModelSourceKind.None)
            table.Source ??= table.Name;
        table.Name = name;
        Changed();
    }

    /// <summary>Gives a column another name, in all formulas too; where its values come from it is called as before.</summary>
    /// <exception cref="InvalidOperationException">
    /// The table has a column, measure or hierarchy of the name, or is a calculated one: then its formula says what its columns are called; or the
    /// name has more than 100 characters.
    /// </exception>
    public void Rename(ModelColumn column, string name)
    {
        ArgumentNullException.ThrowIfNull(column);
        name = Named(name);
        var table = column.Table;
        if (table[name] is { } other && other != column || table.Measures.Any(m => Same(m.Name, name)) || table.Hierarchies.Any(h => Same(h.Name, name)))
            throw new InvalidOperationException($"The table {table} has a column, measure or hierarchy {name}.");
        if (table.Formula != null && column.Formula == null)
            throw new InvalidOperationException($"The formula of the table {table} says what its columns are called.");
        Rewrite(WithNames(column.Name), column, (use, _) => Alone(use, name, column) ? DaxLexer.Table(table.Name) + DaxLexer.Bracket(name) : DaxLexer.Bracket(name));
        if (table.SourceKind != ModelSourceKind.None && column.Formula == null)
            column.Source ??= column.Name;
        column.Name = name;
        Changed();
    }

    /// <summary>Gives a measure another name, in all formulas too.</summary>
    /// <exception cref="InvalidOperationException">The model has a measure of the name, or the table a column; or the name has more than 255 characters.</exception>
    public void Rename(ModelMeasure measure, string name)
    {
        ArgumentNullException.ThrowIfNull(measure);
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (Measure(name) is { } other && other != measure || measure.Table[name] != null)
            throw new InvalidOperationException($"There is a measure or column {name}.");
        if (name.Length > LongestMeasure)
            throw new InvalidOperationException($"The name {name} has more than {LongestMeasure} characters.");
        Rewrite(WithNames(measure.Name), measure, (use, _) =>
        {
            var written = use.Part == null ? name : $"_{name} {use.Part}";
            return Alone(use, written, measure) ? DaxLexer.Table(measure.Table.Name) + DaxLexer.Bracket(written) : DaxLexer.Bracket(written);
        });
        measure.Name = name;
        Changed();
    }

    /// <summary>Whether a name that stands alone in brackets could mean something else under a new name: then its table goes before it.</summary>
    bool Alone(FormulaNames.Use use, string name, object item) =>
        use.IsAlone && tables.Exists(t => t[name] is { } column && !ReferenceEquals(column, item) || t.Measures.Any(m => Same(m.Name, name) && !ReferenceEquals(m, item)));

    /// <summary>Puts another text in the place of every name that means something.</summary>
    static void Rewrite(IEnumerable<(Written Formula, Syntax Syntax, IReadOnlyList<FormulaNames.Use> Names)> formulas, object item, Func<FormulaNames.Use, string, string> write)
    {
        // What the names mean is looked up before the first text changes.
        foreach (var (formula, _, names) in formulas.ToList())
        {
            var text = formula.Text;
            foreach (var use in names.Reverse())
            {
                if (!ReferenceEquals(use.Item, item))
                    continue;
                // Of a table before brackets only the start is known.
                var length = use.Length >= 0 ? use.Length : DaxLexer.Read(formula.Text[use.Start..])[0].Length;
                text = string.Concat(text.AsSpan(0, use.Start), write(use, formula.Text.Substring(use.Start, length)), text.AsSpan(use.Start + length));
            }
            if (text != formula.Text)
                formula.Set(text);
        }
    }
}
