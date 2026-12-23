namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>What a formula calculates.</summary>
enum FormulaKind : byte
{
    /// <summary>A value or a table: whichever it is.</summary>
    Any,
    Measure,
    Column,
    Table,
}

/// <summary>
/// Tells what the names in the formulas of a model mean. Calculation says it, by the rows at hand and the variables; for what it does not come to,
/// in a formula that is wrong, it is told by what is written.
/// </summary>
sealed class FormulaNames
{
    readonly DataModel model;
    readonly Program program;
    readonly Dictionary<NameSyntax, object?> named = new(ReferenceEqualityComparer.Instance);

    public FormulaNames(DataModel model) => (this.model, program) = (model, new Program(ModelStore.Of(model)) { Named = named });

    /// <summary>One name in a formula: that of a table or, in brackets, of a column or measure.</summary>
    /// <param name="Item">The table, column or measure of the model; null for a variable and for what the formula makes itself.</param>
    /// <param name="Part">For a measure that belongs to a key figure which part of it: Goal, Status or Trend.</param>
    /// <param name="IsAlone">Whether a name in brackets stands without a table.</param>
    public readonly record struct Use(int Start, int Length, DaxTokenKind Kind, object? Item, string? Part = null, bool IsAlone = false);

    public static bool IsQuery(string text)
    {
        foreach (var token in DaxLexer.Read(text))
        {
            if (token.Kind is not (Lexeme.Space or Lexeme.Comment))
                return token.Kind == Lexeme.Word && DaxWords.Of(text.AsSpan(token.Start, token.Length)) is DaxWord.Define or DaxWord.Evaluate;
        }
        return false;
    }

    /// <summary>The names in a formula, in the order of its text.</summary>
    /// <param name="home">The table it belongs to.</param>
    /// <param name="error">What is wrong with it; null for nothing.</param>
    public IReadOnlyList<Use> In(Syntax syntax, ModelTable? home, FormulaKind kind, out DaxException? error)
    {
        error = null;
        try
        {
            if (syntax is QuerySyntax query)
                Query.Look(model, query, named);
            else
            {
                var store = home == null ? null : Array.Find(program.Store.Tables, t => ReferenceEquals(t.Table, home));
                var binder = new Binder(program, store) { Calculated = kind == FormulaKind.Column ? store : null };
                switch (kind)
                {
                    case FormulaKind.Column: binder.Over(Schema.Of(store!), out _, () => binder.Scalar(syntax)); break;
                    case FormulaKind.Table: binder.Table(syntax); break;
                    case FormulaKind.Measure: binder.Scalar(syntax); break;
                    default: binder.Bind(syntax); break;
                }
            }
        }
        catch (DaxException e)
        {
            error = e;
        }
        var uses = new List<Use>();
        var (variables, texts) = (new HashSet<string>(StringComparer.OrdinalIgnoreCase), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var part in syntax.All())
        {
            switch (part)
            {
                case VariableSyntax variable:
                    variables.Add(variable.Name);
                    uses.Add(new Use(variable.NameStart, variable.Name.Length, DaxTokenKind.Variable, null));
                    break;
                case FunctionSyntax function:
                    variables.UnionWith(function.Parameters.Select(p => p.Name));
                    break;
                case ConstantSyntax { Value.Kind: ModelValue.TextKind } text:
                    texts.Add(text.Value.Text);
                    break;
            }
        }
        foreach (var name in syntax.All().OfType<NameSyntax>())
            Add(name);
        uses.Sort((a, b) => a.Start.CompareTo(b.Start));
        return uses;

        void Add(NameSyntax name)
        {
            var known = named.TryGetValue(name, out var meaning);
            if (name.Column == null)
            {
                var table = known ? (meaning as TableStore)?.Table : variables.Contains(name.Table!) && !name.Quoted ? null : model[name.Table!];
                if (table != null)
                    uses.Add(new Use(name.Start, name.Length, DaxTokenKind.Table, table));
                else if (variables.Contains(name.Table!) && !name.Quoted)
                    uses.Add(new Use(name.Start, name.Length, DaxTokenKind.Variable, null));
                return;
            }
            // The brackets end the name; before them stands the table. That is none of the model for a column the formula has named in a text.
            var bracket = DaxLexer.Bracket(name.Column).Length;
            var (start, alone) = (name.End - bracket, name.Table == null);
            if (!alone && !(known && meaning == null) && model[name.Table!] is { } owner)
                uses.Add(new Use(name.Start, -1, DaxTokenKind.Table, owner));
            var item = known ? meaning : alone ? program.Find(name.Column) ?? (object?)(texts.Contains(name.Column) ? null : home?[name.Column])
                : model[name.Table!]?[name.Column] ?? (program.Find(name.Column) is { } own && DataModel.Same(own.Home.Name, name.Table!) ? own : (object?)null);
            uses.Add(item is Program.Measure measure ? new Use(start, bracket, DaxTokenKind.Measure, measure.Model, measure.Part, alone)
                : new Use(start, bracket, DaxTokenKind.Column, item is ColumnStore column ? column.Model : item as ModelColumn, null, alone));
        }
    }

    /// <summary>The pieces of a text; what the names mean where it is known, and else by how they look.</summary>
    public static IReadOnlyList<DaxToken> Tokens(string text, DataModel? model, IReadOnlyList<Use> uses)
    {
        var all = DaxLexer.Read(text).FindAll(t => t.Kind is not (Lexeme.Space or Lexeme.End));
        var written = all.FindAll(t => t.Kind != Lexeme.Comment);
        var variables = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 1; i < written.Count; i++)
        {
            if (Word(written[i - 1]) == DaxWord.Var)
                variables.Add(Of(written[i]));
        }
        var meanings = new Dictionary<int, Use>();
        foreach (var use in uses)
            meanings.TryAdd(use.Start, use);
        var tokens = new List<DaxToken>(all.Count);
        var (at, shaped, before) = (0, false, default(Token));
        foreach (var token in all)
        {
            if (token.Kind == Lexeme.Comment)
            {
                tokens.Add(new DaxToken(DaxTokenKind.Comment, token.Start, token.Length));
                continue;
            }
            var next = ++at < written.Count ? written[at] : default;
            shaped |= Word(token) == DaxWord.Shape && Word(before) == DaxWord.Visual;
            var (kind, item) = meanings.TryGetValue(token.Start, out var use) ? (use.Kind, use.Item) : Look(token, next);
            tokens.Add(new DaxToken(kind, token.Start, token.Length, item));
            before = token;
        }
        return tokens;

        string Of(Token token) => text.Substring(token.Start, token.Length);

        DaxWord Word(Token token) => token.Kind == Lexeme.Word ? DaxWords.Of(text.AsSpan(token.Start, token.Length)) : DaxWord.None;

        (DaxTokenKind, object?) Look(Token token, Token next)
        {
            switch (token.Kind)
            {
                case Lexeme.Quoted:
                    return (DaxTokenKind.Table, model?[DaxLexer.Inside(text, token)]);
                case Lexeme.Bracketed:
                    var name = DaxLexer.Inside(text, token);
                    if (before.Kind is Lexeme.Quoted or Lexeme.Word && tokens is [.., { Kind: DaxTokenKind.Table } table])
                    {
                        var own = table.Item as ModelTable;
                        return own?.Measures.FirstOrDefault(m => DataModel.Same(m.Name, name)) is { } its ? (DaxTokenKind.Measure, its) : (DaxTokenKind.Column, own?[name]);
                    }
                    return model?.Measure(name) is { } measure ? (DaxTokenKind.Measure, measure) : (DaxTokenKind.Column, null);
                case Lexeme.Number: return (DaxTokenKind.Number, null);
                case Lexeme.Text or Lexeme.Date: return (DaxTokenKind.Text, null);
                case Lexeme.Parameter: return (DaxTokenKind.Parameter, null);
                case Lexeme.Bad: return (DaxTokenKind.Unknown, null);
                case not Lexeme.Word: return (DaxTokenKind.Operator, null);
            }
            var word = Word(token);
            if (word is not DaxWord.None && (word < DaxWord.With || shaped || word is DaxWord.With or DaxWord.Visual or DaxWord.Shape) && !(word is DaxWord.True or DaxWord.False && next.Kind == Lexeme.Open))
                return (DaxTokenKind.Keyword, null);
            if (next.Kind == Lexeme.Open)
                return (DaxTokenKind.Function, null);
            if (variables.Contains(Of(token)))
                return (DaxTokenKind.Variable, null);
            var known = model?[Of(token)];
            return known != null || next.Kind == Lexeme.Bracketed ? (DaxTokenKind.Table, known) : (DaxTokenKind.Word, null);
        }
    }
}
