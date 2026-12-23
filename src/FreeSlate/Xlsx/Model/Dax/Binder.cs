namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>A table whose rows a function goes over, while its formula for each row is made ready.</summary>
sealed class RowScope(Schema schema, int place)
{
    public readonly Schema Schema = schema;
    public readonly int Place = place;

    /// <summary>Whether the filters the row becomes join those there are (<see cref="TableNode.Keeps"/>).</summary>
    public bool Keeps;

    /// <summary>The places of the groups of a SUMMARIZE that stand between here and the row (<see cref="TableValue.Covered"/>).</summary>
    public int[] Behind = [];

    /// <summary>Whether a CALCULATE between here and the row has made filters of it.</summary>
    public bool Filtered;

    /// <summary>
    /// Whether an ALLSELECTED knows nothing of the other rows, so that nothing comes in the place of the one at hand. Excel remembers them where an
    /// ALLSELECTED of what they filter stands in what is calculated for each row or in a measure called there, but it does not look for one in the
    /// values of variables (measured, tests/corpus/xlsx/questions/dax/58 and 59): MAXX(FILTER(VALUES(Products[Color]), Products[Color] &lt;&gt; "Red"),
    /// VAR c = ALLSELECTED(Products[Color]) RETURN COUNTROWS(c)) counts red too, and does not with another ALLSELECTED(Products[Color]) behind RETURN,
    /// calculated or not. The groups of SUMMARIZE and the cells of SUMMARIZECOLUMNS are never forgotten.
    /// </summary>
    public bool Forgotten;

    /// <summary>
    /// Whether the row is no longer at hand there: what CALCULATE calculates sees the filters the rows outside have become, and not the rows
    /// (measured: SUMX(Products, CALCULATE(Products[Price])) is an error; a variable keeps its value).
    /// </summary>
    public bool Hidden;

    /// <summary>
    /// For the condition of a CALCULATE the columns it names, which are added as they are met: each name in brackets there means a column that is
    /// filtered and not the row outside.
    /// </summary>
    public List<ColumnInfo>? Open;

    public int Find(string? table, string column)
    {
        var columns = Open ?? (IReadOnlyList<ColumnInfo>)Schema.Columns;
        for (var i = 0; i < columns.Count; i++)
        {
            if (DataModel.Same(columns[i].Name, column) && (table == null || columns[i].Table is { } own && DataModel.Same(own, table)))
                return i;
        }
        return -1;
    }
}

/// <summary>
/// Makes of a formula as it is written what calculates it: finds the tables, columns, measures and variables it names, the types of all its parts,
/// and hands every function its arguments.
/// </summary>
sealed partial class Binder
{
    public readonly Program Program;
    public readonly ModelStore Store;

    /// <summary>The table the formula belongs to: a measure's, a calculated column's. A name in brackets alone may be one of its columns.</summary>
    public readonly TableStore? Home;

    readonly List<RowScope> scopes = [];
    readonly List<(string Name, int Place, Node Value)> variables = [];
    int rows, places;

    /// <summary>What each ALLSELECTED made ready so far speaks of, but for those in the values of variables (<see cref="RowScope.Forgotten"/>).</summary>
    ColumnSet selected = ColumnSet.None;

    public Binder(Program program, TableStore? home) => (Program, Store, Home) = (program, program.Store, home);

    /// <summary>The formula with the room it needs.</summary>
    public Body Finish(Node root, string name) => new() { Root = root, Rows = rows, Variables = places, Name = name, Selected = selected };

    public static DaxException Wrong(string message, Syntax at) => new(DaxError.Meaning, message, at.Start, at.Length);

    static DaxException Unknown(string message, Syntax at) => new(DaxError.Name, message, at.Start, at.Length);

    /// <summary>A part that gives one value; a table of one column counts as one, if it has one row at the most.</summary>
    public ScalarNode Scalar(Syntax syntax)
    {
        var node = Bind(syntax);
        if (node is ScalarNode scalar)
            return scalar;
        var table = (TableNode)node;
        if (table.Schema.Columns.Length != 1)
            throw Wrong("A value is expected here, not a table of several columns.", syntax);
        return new OnlyValueNode(table) { Start = syntax.Start, End = syntax.End };
    }

    /// <summary>A part that gives one value of a type; another is converted.</summary>
    public ScalarNode Scalar(Syntax syntax, DaxType type)
    {
        var node = Scalar(syntax);
        if (node.Type == DaxType.Binary && type is not (DaxType.Binary or DaxType.Variant))
            throw Wrong("Bytes cannot be converted.", syntax);
        return ConvertNode.To(node, type);
    }

    public TableNode Table(Syntax syntax)
    {
        wanted = syntax;
        return Bind(syntax) as TableNode ?? throw Wrong("A table is expected here.", syntax);
    }

    public Node Bind(Syntax syntax)
    {
        Run.EnoughStack();
        // dt"2024-01-31" came with newer engines.
        if (syntax is ConstantSyntax { Value.Kind: ModelValue.DateKind })
            Program.Newer = true;
        Node node = syntax switch
        {
            ConstantSyntax constant => new ConstantNode(constant.Value),
            NameSyntax name => Name(name),
            CallSyntax call => Call(call),
            ChainSyntax chain => Chain(chain),
            UnarySyntax { Op: Operator.Not } not => new NotNode(Condition(not.Operand)),
            UnarySyntax { Op: Operator.Minus } minus => Placed(minus, () => new NegativeNode(Scalar(minus.Operand))),
            UnarySyntax plus => Scalar(plus.Operand),
            RowsSyntax table => Written(table),
            LetSyntax let => Let(let),
            ParameterSyntax parameter => new ParameterNode(parameter.Name),
            ForeignSyntax foreign => Foreign(foreign),
            TupleSyntax => throw Wrong("Values in parentheses with commas between them stand only before IN and in the rows of a table.", syntax),
            _ => throw Wrong("This cannot be calculated.", syntax),
        };
        if (node.End == 0)
            (node.Start, node.End) = (syntax.Start, syntax.End);
        return node;
    }

    /// <summary>Tells where a part that cannot be made stands.</summary>
    static T Placed<T>(Syntax syntax, Func<T> make)
    {
        try
        {
            return make();
        }
        catch (DaxException e) when (e.Position < 0)
        {
            throw e.At(syntax.Start, syntax.Length);
        }
    }

    // ---- Names

    Node Name(NameSyntax name)
    {
        if (name.Column == null)
            return TableOrVariable(name);
        return Column(name) ?? throw Alone(name);
    }

    Node TableOrVariable(NameSyntax name)
    {
        if (Variable(name.Table!) is { } variable)
            return Means(name, null, variable);
        if (!name.Quoted && !DaxWords.IsPlain(name.Table!, true))
            throw new DaxException(DaxError.Syntax, $"{name.Table} is a word of the language{(IsKnown(name) ? $": the table is written '{name.Table}'" : "")}.", name.Start, name.Length);
        if (Program.Tables.TryGetValue(name.Table!, out var made))
            return Means(name, null, new VariableTableNode(made.Place, (TableNode)made.Value, true));
        if (Store[name.Table!] is { } table)
            return Means(name, table, new ModelTableNode(table));
        throw Unknown($"There is no table or variable {DaxLexer.Table(name.Table!)}{Visually}.", name);
    }

    string Visually => Visual == null ? "" : " in the visual, whose calculations see nothing else";

    /// <summary>Notes what a name means, for somebody who asks.</summary>
    public T Means<T>(NameSyntax name, object? meaning, T made)
    {
        if (Program.Named is { } named)
            named[name] = meaning;
        return made;
    }

    /// <summary>The column of the model that a column of a table is itself; null for one that a formula has made, also of one of the model.</summary>
    public static ColumnStore? Itself(ColumnInfo column) => column is { Table: not null, Source: { } source } && DataModel.Same(column.Name, source.Name) ? source : null;

    /// <summary>The variable of a name; those defined last hide those before them.</summary>
    Node? Variable(string name)
    {
        for (var i = variables.Count - 1; i >= 0; i--)
        {
            var (own, place, value) = variables[i];
            if (string.Equals(own, name, StringComparison.OrdinalIgnoreCase))
                return value is TableNode table ? new VariableTableNode(place, table, false) : new VariableNode(place, (ScalarNode)value, false);
        }
        if (Program.Variables.TryGetValue(name, out var shared))
            return shared.Value is TableNode table ? new VariableTableNode(shared.Place, table, true) : new VariableNode(shared.Place, (ScalarNode)shared.Value, true);
        return null;
    }

    /// <summary>A column of a row at hand, or a measure; null where the name is neither.</summary>
    ScalarNode? Column(NameSyntax name)
    {
        var (table, column) = (name.Table, name.Column!);
        for (var i = scopes.Count - 1; i >= 0; i--)
        {
            var scope = scopes[i];
            if (scope.Hidden)
                continue;
            // A condition of CALCULATE: the columns it names are the ones to filter.
            if (scope.Open is { } open)
            {
                if (Find(name) is not { } filtered)
                    continue;
                var place = open.FindIndex(c => ReferenceEquals(c.Source, filtered));
                if (place < 0)
                {
                    place = open.Count;
                    open.Add(ColumnInfo.Of(filtered));
                }
                return Means(name, filtered, new ColumnNode(scope.Place, place, open[place]));
            }
            var at = scope.Find(table, column);
            if (at >= 0)
                return Means(name, Itself(scope.Schema.Columns[at]), Reads(new ColumnNode(scope.Place, at, scope.Schema.Columns[at])));
        }
        if (Program.Find(column) is { } measure && (table == null || DataModel.Same(measure.Home.Name, table)))
        {
            Means(name, measure, 0);
            if (InCondition)
                throw Wrong($"The measure {name} cannot stand in a condition among the filters of CALCULATE; FILTER takes one.", name);
            var body = measure.Body(Program);
            Selects(body.Selected);
            return new MeasureNode(measure, body, Transition());
        }
        // In the calculation of a visual [Sales] is what the cell has, also after COLLAPSE has gone to another.
        return Visual != null && Find(name) is { } own ? Means(name, own, Cell(own)) : null;
    }

    /// <summary>Whether a name without brackets is that of a variable or a table.</summary>
    public bool IsKnown(NameSyntax name) => Variable(name.Table!) != null || Program.Tables.ContainsKey(name.Table!) || Store[name.Table!] != null;

    /// <summary>Whether there is a row at hand that has the column.</summary>
    public bool HasRow(ColumnStore column) => scopes.Exists(s => s.Open == null && !s.Hidden && s.Schema.Find(column) >= 0);

    /// <summary>Why a name in brackets has no value here.</summary>
    DaxException Alone(NameSyntax name)
    {
        if (Find(name) is { } column)
        {
            return Wrong(scopes.Exists(s => s.Hidden && s.Schema.Find(column) >= 0)
                ? $"The column {column} has no single value here: CALCULATE has made filters of the rows outside. A variable before it keeps the value of the row."
                : $"The column {column} has no single value here: there is no row at hand. An aggregation such as SUM or MAX gives one.", name);
        }
        if (name.Table != null && Store[name.Table] == null && !Program.Tables.ContainsKey(name.Table))
            return Unknown($"There is no table {DaxLexer.Table(name.Table)}{Visually}.", name);
        return Unknown($"There is no column or measure {name}{Visually}.", name);
    }

    /// <summary>The column of the model a name means; null where there is none.</summary>
    public ColumnStore? Find(NameSyntax name)
    {
        if (name.Column == null)
            return null;
        if (name.Table != null)
            return Store[name.Table]?[name.Column];
        // A measure goes before a column of the formula's own table.
        return Home != null && Program.Find(name.Column) == null ? Home[name.Column] : null;
    }

    /// <summary>An argument that names a column of the model.</summary>
    public ColumnStore Column(Syntax? syntax, string function)
    {
        if (syntax is NameSyntax name)
        {
            if (Find(name) is { } column)
                return Means(name, column, column);
            if (name.Column == null)
                throw Wrong($"{function} needs a column here, not a table.", name);
            throw Alone(name);
        }
        throw syntax == null ? new DaxException(DaxError.Meaning, $"{function} needs a column.") : Wrong($"{function} needs the name of a column here.", syntax);
    }

    /// <summary>A word that is no name of anything: ASC, DAY, BOTH.</summary>
    public string? Word(Syntax? syntax) => syntax is NameSyntax { Column: null, Quoted: false } name ? name.Table!.ToUpperInvariant() : null;

    // ---- Rows and variables

    /// <summary>
    /// The table a function goes over row by row. KEEPFILTERS stands there and among the filters of CALCULATE, nowhere else (measured: DISTINCT,
    /// CROSSJOIN, UNION, a variable and a second KEEPFILTERS do not take it).
    /// </summary>
    public TableNode Each(Syntax syntax)
    {
        if (syntax is not CallSyntax call || DaxFunctions.Find(call.Name) is not { Name: "KEEPFILTERS" } function)
            return Table(syntax);
        function.Check(call);
        var table = Table(call.Arguments[0]!);
        table.Keeps = true;
        return table;
    }

    /// <summary>Makes ready what a function does for each row of a table.</summary>
    public T Over<T>(TableNode table, out int place, Func<T> make) => Over(table.Schema, out place, make, table.Keeps);

    public T Over<T>(Schema schema, out int place, Func<T> make, bool keeps = false)
    {
        var scope = Enter(schema);
        (place, scope.Keeps) = (scope.Place, keeps);
        var before = selected;
        selected = ColumnSet.None;
        try
        {
            var made = make();
            scope.Forgotten = selected.IsEmpty || !selected.Overlaps(FilterArgument.Filtered(schema));
            return made;
        }
        finally
        {
            selected = before.And(selected);
            scopes.RemoveAt(scopes.Count - 1);
        }
    }

    /// <summary>Notes what an ALLSELECTED speaks of.</summary>
    public void Selects(ColumnSet columns)
    {
        if (!columns.IsEmpty)
            selected = selected.And(columns);
    }

    RowScope Enter(Schema schema)
    {
        if (scopes.Count > 512)
            throw new DaxException(DaxError.Limit, "The formula is nested too deeply.");
        var scope = new RowScope(schema, rows++);
        scopes.Add(scope);
        return scope;
    }

    /// <summary>The scopes of rows from the innermost one outwards.</summary>
    public IEnumerable<RowScope> Scopes => Enumerable.Reverse(scopes);

    /// <summary>What CALCULATE makes of the rows at hand: filters. Those an outer one has made filters of are left as they are.</summary>
    public Transition? Transition()
    {
        var open = scopes.FindAll(s => !s.Filtered && s.Open == null);
        if (open.Count == 0)
            return null;
        whole = true;
        return new Transition([.. open.Select(s => new Transition.Row(s, s.Behind))]);
    }

    /// <summary>The columns of the model that rows were asked for since <see cref="Reading"/> began, and whether a row was looked at as a whole.</summary>
    ColumnSet? read;
    bool whole;

    /// <summary>Makes something ready and tells which columns of the rows at hand it reads.</summary>
    /// <param name="columns">Null where it looks at a row as a whole: a measure does, and every CALCULATE.</param>
    public T Reading<T>(Func<T> make, out ColumnSet? columns)
    {
        var (readBefore, wholeBefore) = (read, whole);
        (read, whole) = (new ColumnSet(), false);
        try
        {
            var made = make();
            columns = whole ? null : read;
            return made;
        }
        finally
        {
            (read, whole) = (readBefore == null ? null : readBefore.And(read), whole || wholeBefore);
        }
    }

    ColumnNode Reads(ColumnNode column)
    {
        direct |= Node.Bit(column.Place);
        if (column.Info.Source is { } source)
            read?.Add(source);
        return column;
    }

    /// <summary>Makes ready what is calculated under filters that the rows at hand have become: they are at hand no longer.</summary>
    public T Inside<T>(Func<T> make)
    {
        var before = scopes.ConvertAll(s => (Scope: s, s.Filtered, s.Hidden));
        foreach (var scope in scopes)
            scope.Filtered = scope.Hidden = true;
        try
        {
            return make();
        }
        finally
        {
            foreach (var (scope, filtered, hidden) in before)
                (scope.Filtered, scope.Hidden) = (filtered, hidden);
        }
    }

    Node Let(LetSyntax let)
    {
        var own = new (int, Node)[let.Variables.Length];
        var before = variables.Count;
        try
        {
            for (var i = 0; i < own.Length; i++)
            {
                var variable = let.Variables[i];
                CheckName(variable, variables.Skip(before).Select(v => v.Name));
                var known = selected;
                var value = Bind(variable.Value);
                selected = known;
                own[i] = (places, value);
                variables.Add((variable.Name, places++, value));
            }
            var body = Bind(let.Body);
            return body is TableNode table ? new LetTableNode(own, table) : new LetNode(own, (ScalarNode)body);
        }
        finally
        {
            variables.RemoveRange(before, variables.Count - before);
        }
    }

    /// <summary>Refuses names for variables that mean something else: a table, a function, another variable of the same VAR … RETURN (measured).</summary>
    public void CheckName(VariableSyntax variable, IEnumerable<string> others)
    {
        var name = variable.Name;
        var reason = DaxWords.IsReserved(name) ? "is a word of the language" : Store[name] != null ? "is a table" : others.Contains(name, StringComparer.OrdinalIgnoreCase) ? "is there already" : null;
        if (reason != null)
            throw new DaxException(DaxError.Name, $"A variable cannot be called {name}: that {reason}.", variable.NameStart, name.Length);
    }

    // ---- Operators

    /// <summary>A part that counts as true or false: a number or date does by not being zero (measured), a text by what it reads as.</summary>
    public ScalarNode Condition(Syntax syntax)
    {
        var node = Scalar(syntax);
        return node.Type is DaxType.Binary ? throw Wrong($"A {node.Type.Called()} is neither true nor false.", syntax) : node;
    }

    ScalarNode Chain(ChainSyntax chain)
    {
        var op = chain.Rest[0].Op;
        switch (op)
        {
            case Operator.And or Operator.Or:
                return new ConditionsNode(op == Operator.And, [Condition(chain.First), .. chain.Rest.Select(r => Condition(r.Operand))]);
            case Operator.Join:
                return new JoinNode([Joined(chain.First), .. chain.Rest.Select(r => Joined(r.Operand))]);
            case Operator.Add or Operator.Subtract or Operator.Multiply or Operator.Divide or Operator.Power:
                return Placed(chain, () => new ReckonNode(Scalar(chain.First), Array.ConvertAll(chain.Rest, r => (r.Op, Scalar(r.Operand)))));
        }
        if (chain.Rest.Length > 256)
            throw new DaxException(DaxError.Limit, "The formula is nested too deeply.", chain.Start, chain.Length);
        if (op == Operator.In)
        {
            var found = In(chain.First, chain.Rest[0].Operand);
            return chain.Rest.Length == 1 ? found : Compared(found, chain, 1);
        }
        return Compared(Scalar(chain.First), chain, 0);

        ScalarNode Joined(Syntax part) => Scalar(part) is var node && node.Type == DaxType.Binary ? throw Wrong("Bytes are no text.", part) : node;
    }

    ScalarNode Compared(ScalarNode left, ChainSyntax chain, int from)
    {
        for (var i = from; i < chain.Rest.Length; i++)
        {
            var (op, _, operand) = chain.Rest[i];
            if (op == Operator.In)
                throw Wrong("IN stands between a value and a table.", operand);
            if (op == Operator.StrictEqual)
                Program.Newer = true;
            var right = Scalar(operand);
            if (!Comparison.Fits(left.Type, right.Type))
                throw new DaxException(DaxError.Meaning, $"A {left.Type.Called()} cannot be compared with a {right.Type.Called()}; VALUE and FORMAT convert one to the other.", chain.Start, chain.Length);
            left = new CompareNode(op, left, right) { Start = chain.First.Start, End = operand.End };
        }
        return left;
    }

    InNode In(Syntax left, Syntax right)
    {
        var values = left is TupleSyntax tuple ? Array.ConvertAll(tuple.Items, Scalar) : [Scalar(left)];
        var table = Table(right);
        if (table.Schema.Columns.Length != values.Length)
            throw Wrong($"The table has {table.Schema.Columns.Length} columns, not {values.Length} as there are values.", right);
        for (var i = 0; i < values.Length; i++)
        {
            // A column of nothing but blanks is one of whole numbers (measured: "" IN {BLANK()} is an error).
            var type = table.Schema.Columns[i].Type is var own && own == DaxType.Blank ? DaxType.Whole : own;
            if (!Comparison.Fits(values[i].Type, type))
                throw Wrong($"A {values[i].Type.Called()} cannot be among values of the type {type.Called()}.", left);
        }
        return new InNode(values, table);
    }

    // ---- Functions

    Node Call(CallSyntax call)
    {
        if (Program.Functions.TryGetValue(call.Name, out var own))
            return Written(call, own);
        if (DaxFunctions.Find(call.Name) is not { } function)
            throw new DaxException(DaxError.Name, $"There is no function {call.Name}.", call.Start, call.NameLength);
        if (function.IsNewer)
            Program.Newer = true;
        function.Check(call);
        return Placed(call, () => function.Bind(this, call));
    }
}
