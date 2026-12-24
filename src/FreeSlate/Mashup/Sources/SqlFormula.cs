using System.Security.Cryptography;
using System.Text;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>
/// Writes a statement of the language SQL as a formula (<c>SqlExpression.ToExpression</c>): a function that takes a record of
/// tables. Which steps there are, their order and how columns are called on the way are Excel's (measured,
/// questions/m/qe-sql.txt); the numbers of the names begin with 1, and what Excel names by chance is named after the
/// statement. What Excel does not get through - <c>having</c>, <c>between</c>, <c>like</c>, <c>union</c> - is written in the same way.
/// </summary>
sealed class SqlFormula
{
    public static void Add(LibraryBuilder to) =>
        to.Function("SqlExpression.ToExpression", "(sql as text, environment as record) as text", c =>
        {
            var (text, environment) = (c.Text(0), c.Record(1));
            try
            {
                return MText.Of(new SqlFormula(text, environment).Whole(SqlSyntax.Read(text)));
            }
            catch (SqlSyntax.Refused refused)
            {
                throw MException.Expression($"The statement is not understood: {refused.Message}.", c[0]);
            }
        });

    /// <summary>A column on the way: where it comes from, its name there, and the name it has in the steps.</summary>
    sealed record Column(string? Table, string Name, string Inner, MType Type);

    /// <summary>A piece of a formula, how firmly it holds together, and the type of what it gives.</summary>
    readonly record struct Written(string Text, Level Level, MType Type);

    enum Level { Loose, Or, And, Equal, Sum, Product, Sign, Whole }

    readonly MRecord environment;
    readonly string hidden;
    int names, hiddenNames;

    SqlFormula(string text, MRecord environment)
    {
        this.environment = environment;
        hidden = Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..32];
    }

    // --- Steps -------------------------------------------------------------------------------------------------------------

    /// <summary>Steps that follow each other: <c>let … in</c>, or the only one as it is.</summary>
    sealed class Steps(SqlFormula of)
    {
        // A step that uses another one names it between these two, which no text of a formula holds.
        const char Open = '\u0001', Close = '\u0002';

        readonly List<(string Name, string Text)> all = [];

        public int Count => all.Count;

        /// <summary>Adds a step and gives its name, as others use it.</summary>
        public string Add(string text)
        {
            var name = of.Name();
            all.Add((name, text));
            return Open + name + Close;
        }

        public string Block()
        {
            if (all.Count == 1)
                return Bare(all[0].Text);
            var text = new StringBuilder("let");
            for (var i = 0; i < all.Count; i++)
                text.Append(i > 0 ? "," : "").Append("\r\n    ").Append(all[i].Name).Append(" = ").Append(Bare(all[i].Text).Replace("\r\n", "\r\n    ", StringComparison.Ordinal));
            return text.Append("\r\nin\r\n    ").Append(all[^1].Name).ToString();
        }

        /// <summary>The steps one within the other, as they stand within an expression.</summary>
        public string Nested()
        {
            var text = all[^1].Text;
            for (var i = all.Count - 2; i >= 0; i--)
                text = text.Replace(Open + all[i].Name + Close, all[i].Text, StringComparison.Ordinal);
            return Bare(text);
        }

        /// <summary>Names of steps around these stay, as those between brackets of their own.</summary>
        string Bare(string text)
        {
            foreach (var (name, _) in all)
                text = text.Replace(Open + name + Close, name, StringComparison.Ordinal);
            return text;
        }
    }

    string Name() => ++names > 100_000 ? throw new SqlSyntax.Refused("it makes too many steps") : "t" + names;

    static string Text(string text) => MWriter.TextText(text);

    static string Field(string name) => "[" + (name.Contains("..", StringComparison.Ordinal) ? "#" + Text(name) : MashupNames.FieldText(name)) + "]";

    static string List(IEnumerable<string> items) => "{" + string.Join(", ", items) + "}";

    // --- Queries -----------------------------------------------------------------------------------------------------------

    string Whole(SqlSelect query)
    {
        var (text, _) = Renamed(query, null);
        return "(environment) => " + text.Replace("\u0001", "", StringComparison.Ordinal).Replace("\u0002", "", StringComparison.Ordinal);
    }

    /// <summary>A query with the names of its columns, or with those a query around it knows them by.</summary>
    (string Text, List<Column> Columns) Renamed(SqlSelect query, string? alias, List<Column>? like = null)
    {
        if (query.Others.Count > 0)
            return Together(query, alias);
        var (steps, results) = Select(query);
        if (like != null && like.Count != results.Count)
            throw new SqlSyntax.Refused("the queries put together have different numbers of columns");
        List<Column> columns = [.. results.Select((r, i) => new Column(alias, like?[i].Name ?? r.Name, (alias == null ? "" : alias + ".") + (like?[i].Name ?? r.Name), r.Type))];
        return ($"Table.RenameColumns({steps.Block()}, {List(results.Zip(columns, (r, c) => List([Text(r.Inner), Text(c.Inner)])))})", columns);
    }

    /// <summary>The rows of several queries.</summary>
    (string Text, List<Column> Columns) Together(SqlSelect query, string? alias)
    {
        var steps = new Steps(this);
        var (first, columns) = Renamed(query with { OrderBy = [], Others = [] }, null);
        var last = steps.Add(first);
        foreach (var (other, isAll) in query.Others)
        {
            var next = steps.Add(Renamed(other, null, columns).Text);
            last = steps.Add($"Table.Combine({List([last, next])})");
            if (!isAll)
                last = steps.Add($"Table.Distinct({last})");
        }
        if (query.OrderBy.Count > 0)
            last = steps.Add(Sorted(last, query.OrderBy, columns, []));
        if (alias == null)
            return (steps.Block(), columns);
        List<Column> named = [.. columns.Select(c => new Column(alias, c.Name, alias + "." + c.Name, c.Type))];
        return ($"Table.RenameColumns({steps.Block()}, {List(columns.Zip(named, (c, n) => List([Text(c.Inner), Text(n.Inner)])))})", named);
    }

    /// <summary>The steps of a query and the columns it gives: those of its own names, and the names they get at the end.</summary>
    (Steps Steps, List<Column> Results) Select(SqlSelect query)
    {
        var steps = new Steps(this);
        var last = "";
        List<Column> columns = [];
        if (query.From == null)
            last = steps.Add("Table.FromRows({{}}, {})");
        else
            last = From(query.From, steps, columns);
        if (query.Where is { } where)
            last = steps.Add(Kept(last, where, columns));
        var items = query.Items;
        var aggregates = new Dictionary<string, Column>();
        if (query.GroupBy.Count > 0 || query.Having != null || items.Any(i => i.Value != null && HasAggregate(i.Value)))
            (last, columns, items) = Grouped(query, steps, last, columns, aggregates);
        else if (query.OrderBy.Any(o => HasAggregate(o.Value)))
            throw new SqlSyntax.Refused("rows are put in order by a value of all of them");
        if (query.Having is { } having)
            last = steps.Add(Kept(last, having, columns, aggregates));

        // What is worked out comes first, and columns that only get another name last.
        var results = new List<Column>();
        var own = new Steps(this);
        var (made, renamed) = (last, new List<Column>());
        var plain = items.Where(i => i.Value is SqlColumn c && (i.Name == null || i.Name == c.Name)).Select(i => Found((SqlColumn)i.Value!, columns).Inner).ToHashSet();
        if (items.Any(i => i.Value == null))
            plain.UnionWith(items.Where(i => i.Value == null).SelectMany(i => All(i, columns)).Select(c => c.Inner));
        foreach (var item in items)
        {
            if (item.Value == null)
                results.AddRange(All(item, columns));
            else if (item.Value is SqlColumn column && Found(column, columns) is var found && (item.Name == null || item.Name == column.Name))
                results.Add(found with { Name = Shown(column.Name) });
            else if (item.Value is SqlColumn other && Found(other, columns) is var source && plain.Add(source.Inner))
            {
                renamed.Add(source with { Name = item.Name! });
                results.Add(new(null, item.Name!, item.Name!, source.Type));
            }
            else
            {
                var name = item.Name ?? Hidden();
                var row = Name();
                var value = Write(item.Value, row, columns);
                made = own.Add($"Table.AddColumn({made}, {Text(name)}, ({row}) => {value.Text}, {TypeText(value.Type)})");
                results.Add(new(null, Shown(name), name, value.Type));
            }
        }
        if (renamed.Count > 0)
            own.Add($"Table.RenameColumns({made}, {List(renamed.Select(r => List([Text(r.Inner), Text(r.Name)])))})");
        if (own.Count > 0)
            last = steps.Add(own.Block());
        if (query.OrderBy.Count > 0)
        {
            // A column that got another name is known by both.
            List<Column> known = [.. columns.Select(c => renamed.Find(r => r.Inner == c.Inner) is { } now ? c with { Inner = now.Name } : c), .. results.Select(r => r with { Table = null })];
            last = steps.Add(Sorted(last, query.OrderBy, known, aggregates));
        }
        if (!(items.Count == 1 && items[0] is { Value: null, Table: null }))
            last = steps.Add($"Table.SelectColumns({last}, {List(results.Select(r => Text(r.Inner)))})");
        if (query.IsDistinct)
            last = steps.Add($"Table.Distinct({last})");
        if (query.Top is { } top)
            steps.Add($"Table.FirstN({last}, {top})");
        return (steps, results);
    }

    static IEnumerable<Column> All(SqlItem item, List<Column> columns) =>
        item.Table == null ? columns : columns.Exists(c => c.Table == item.Table) ? columns.Where(c => c.Table == item.Table) : throw new SqlSyntax.Refused($"there is no table \"{item.Table}\"");

    string Hidden() => $"{hidden}..{++hiddenNames}";

    /// <summary>A name as the result has it: one that nobody gave has two dots on the way and one at the end.</summary>
    string Shown(string name) => name.StartsWith(hidden + "..", StringComparison.Ordinal) ? hidden + name[(hidden.Length + 1)..] : name;

    string Kept(string table, SqlValue condition, List<Column> columns, Dictionary<string, Column>? aggregates = null)
    {
        var row = Name();
        return $"Table.SelectRows({table}, ({row}) => {Write(condition, row, columns, aggregates).Text})";
    }

    string Sorted(string table, IReadOnlyList<(SqlValue Value, bool IsDescending)> by, List<Column> columns, Dictionary<string, Column> aggregates) =>
        $"Table.Sort({table}, {List(by.Select(o =>
        {
            var row = Name();
            return List([$"({row}) => {Write(o.Value, row, columns, aggregates).Text}", o.IsDescending ? "Order.Descending" : "Order.Ascending"]);
        }))})";

    // --- Where rows come from ------------------------------------------------------------------------------------------------

    string From(SqlSource source, Steps steps, List<Column> columns)
    {
        switch (source)
        {
            case SqlTable table:
                var type = environment.Option(table.Name) switch
                {
                    null => throw MException.Expression($"There is no table \"{table.Name}\".", environment),
                    MTableType given => given,
                    MType other => throw MException.NotOfType(other, MType.Table),
                    var value => value.Type as MTableType ?? throw MException.NotOfType(value.Type, MType.Table),
                };
                for (var i = 0; i < type.Columns.Count; i++)
                    columns.Add(new(table.Alias, type.Columns[i], table.Alias + "." + type.Columns[i], type.Row.Fields[i].Type));
                return steps.Add($"Table.PrefixColumns(environment{Field(table.Name)}, {Text(table.Alias)})");
            case SqlInner inner:
                var (text, found) = Renamed(inner.Query, inner.Alias);
                columns.AddRange(found);
                return steps.Add(text);
            case SqlJoin { On: null }:
                // All of them stand there before they are put together.
                List<string> all = [];
                Each(source);
                return all.Aggregate((a, b) => steps.Add($"Table.Join({a}, {{}}, {b}, {{}})"));

                void Each(SqlSource one)
                {
                    if (one is SqlJoin { On: null } both)
                    {
                        Each(both.Left);
                        Each(both.Right);
                    }
                    else
                        all.Add(From(one, steps, columns));
                }
        }
        var join = (SqlJoin)source;
        var own = new Steps(this);
        var (lefts, rights) = (new List<Column>(), new List<Column>());
        var (left, right) = (From(join.Left, own, lefts), From(join.Right, own, rights));
        var (leftKeys, rightKeys, rest) = (new List<string>(), new List<string>(), new List<SqlValue>());
        foreach (var part in Parts(join.On!))
        {
            var (a, b) = part is SqlPair { Sign: "=", Left: SqlColumn x, Right: SqlColumn y } ? (x, y) : (null, null);
            var (isLeft, isRight) = (a != null && Has(lefts, a) && Has(rights, b!), a != null && Has(rights, a) && Has(lefts, b!));
            if (isLeft || isRight)
            {
                leftKeys.Add(Text(Found(isLeft ? a! : b!, lefts).Inner));
                rightKeys.Add(Text(Found(isLeft ? b! : a!, rights).Inner));
            }
            else
                rest.Add(part);
        }
        // Rows that find no partner stay in an outer join: a condition behind it would take them away.
        if (rest.Count > 0 && join.Kind != "Inner")
            throw new SqlSyntax.Refused("an outer join takes equal columns only");
        var last = own.Add($"Table.Join({left}, {List(leftKeys)}, {right}, {List(rightKeys)}, JoinKind.{join.Kind}, null, {List(leftKeys.Select(_ => "Value.NullableEquals"))})");
        List<Column> joined = [.. lefts.Select(c => join.Kind is "RightOuter" or "FullOuter" ? c with { Type = c.Type.Nullable } : c), .. rights.Select(c => join.Kind is "LeftOuter" or "FullOuter" ? c with { Type = c.Type.Nullable } : c)];
        if (rest.Count > 0)
            own.Add(Kept(last, rest.Aggregate((x, y) => new SqlPair("and", x, y)), joined));
        columns.AddRange(joined);
        return steps.Add(own.Block());

        static bool Has(List<Column> columns, SqlColumn column) => columns.Exists(c => c.Name == column.Name && (column.Table == null || c.Table == column.Table));

        static IEnumerable<SqlValue> Parts(SqlValue value) => value is SqlPair { Sign: "and" } both ? Parts(both.Left).Concat(Parts(both.Right)) : [value];
    }

    /// <summary>A column by its name: the last one of that name, as Excel has it; one nobody knows keeps its name, so that the formula tells of it.</summary>
    static Column Found(SqlColumn column, List<Column> columns) =>
        columns.FindLast(c => c.Name == column.Name && (column.Table == null || c.Table == column.Table)) ?? new(column.Table, column.Name, (column.Table == null ? "" : column.Table + ".") + column.Name, MType.Any);

    // --- Groups --------------------------------------------------------------------------------------------------------------

    static readonly HashSet<string> Aggregates = ["count", "sum", "avg", "min", "max", "stdev"];

    static bool HasAggregate(SqlValue value) => value switch
    {
        SqlCall call => Aggregates.Contains(call.Name) || call.Arguments.Any(HasAggregate),
        SqlPair pair => HasAggregate(pair.Left) || HasAggregate(pair.Right),
        SqlSingle single => HasAggregate(single.Value),
        SqlList list => HasAggregate(list.Value) || list.Among.Any(HasAggregate),
        SqlCase cases => cases.Cases.Any(c => HasAggregate(c.When) || HasAggregate(c.Then)) || cases.Otherwise is { } otherwise && HasAggregate(otherwise),
        _ => false,
    };

    /// <summary>The step that makes groups, and the items of the query as columns of what it gives.</summary>
    (string Last, List<Column> Columns, IReadOnlyList<SqlItem> Items) Grouped(SqlSelect query, Steps steps, string last, List<Column> columns, Dictionary<string, Column> aggregates)
    {
        var own = new Steps(this);
        // What is no column is made one before the rows are put into groups.
        var made = new Dictionary<string, Column>();
        Column Made(SqlValue value)
        {
            if (value is SqlColumn column)
                return Found(column, columns);
            var key = Key(value, columns);
            if (made.TryGetValue(key, out var known))
                return known;
            var row = Name();
            var written = Write(value, row, columns);
            var name = Hidden();
            last = own.Add($"Table.AddColumn({last}, {Text(name)}, ({row}) => {written.Text}, {TypeText(written.Type)})");
            return made[key] = new(null, name, name, written.Type);
        }
        List<Column> keys = [.. query.GroupBy.Select(Made)];
        var keyTexts = query.GroupBy.Select(g => Key(g, columns)).ToList();
        List<(string Name, string Text)> added = [];
        List<Column> after = [.. keys];
        List<SqlItem> items = [];

        // Of a group, a value is one of all its rows, or the first of what they have in common.
        Written InGroup(SqlValue value, string row)
        {
            if (value is SqlCall call && Aggregates.Contains(call.Name))
            {
                if (call.Arguments.Count == 0)
                    return new($"Table.RowCount({row})", Level.Whole, MType.Any);
                if (call.Arguments.Count > 1 || HasAggregate(call.Arguments[0]))
                    throw new SqlSyntax.Refused($"\"{call.Name}\" takes one value of each row");
                var of = Made(call.Arguments[0]);
                var list = row + Field(of.Inner);
                var function = call.Name switch { "count" => "Count", "sum" => "Sum", "avg" => "Average", "min" => "Min", "max" => "Max", _ => "StandardDeviation" };
                return new($"List.{function}({(call.IsDistinct ? $"List.Distinct({list})" : list)})", Level.Whole, MType.Any);
            }
            if (value is not SqlConstant && keyTexts.IndexOf(Key(value, columns)) is var at && at >= 0)
                return new($"List.First({row}{Field(keys[at].Inner)})", Level.Whole, keys[at].Type);
            return value is SqlColumn other ? throw new SqlSyntax.Refused($"\"{other.Name}\" stands neither in \"group by\" nor in a value of all rows") : Write(value, row, columns, within: InGroup);
        }

        foreach (var item in query.Items)
        {
            if (item.Value == null)
                throw new SqlSyntax.Refused("groups have no \"*\"");
            if (item.Value is SqlColumn column && (item.Name == null || item.Name == column.Name) && keys.Contains(Found(column, columns)))
            {
                items.Add(item);
                continue;
            }
            var row = Name();
            var written = InGroup(item.Value, row);
            var name = item.Name ?? Hidden();
            added.Add((name, $"({row}) => {written.Text}"));
            var result = new Column(null, name, name, written.Type);
            after.Add(result);
            aggregates.TryAdd(Key(item.Value, []), result);
            items.Add(new(new SqlColumn(null, name), null, null));
        }
        // What only a condition or the order asks for.
        foreach (var value in query.OrderBy.Select(o => o.Value).Append(query.Having).OfType<SqlValue>().SelectMany(AggregatesIn))
        {
            var key = Key(value, []);
            if (aggregates.ContainsKey(key))
                continue;
            var row = Name();
            var written = InGroup(value, row);
            var name = Hidden();
            added.Add((name, $"({row}) => {written.Text}"));
            after.Add(aggregates[key] = new Column(null, name, name, written.Type));
        }
        own.Add($"Table.Group({last}, {List(keys.Select(k => Text(k.Inner)))}, {List(added.Select(a => List([Text(a.Name), a.Text])))})");
        return (steps.Add(own.Block()), after, items);

        static IEnumerable<SqlValue> AggregatesIn(SqlValue value) => value switch
        {
            SqlCall call when Aggregates.Contains(call.Name) => [call],
            SqlCall call => call.Arguments.SelectMany(AggregatesIn),
            SqlPair pair => AggregatesIn(pair.Left).Concat(AggregatesIn(pair.Right)),
            SqlSingle single => AggregatesIn(single.Value),
            SqlList list => list.Among.Prepend(list.Value).SelectMany(AggregatesIn),
            SqlCase cases => cases.Cases.SelectMany(c => AggregatesIn(c.When).Concat(AggregatesIn(c.Then))).Concat(cases.Otherwise is { } otherwise ? AggregatesIn(otherwise) : []),
            _ => [],
        };
    }

    // --- Values --------------------------------------------------------------------------------------------------------------

    /// <summary>What a value is the same as another by: the names of columns count as they are written where no columns are given.</summary>
    string Key(SqlValue value, List<Column> columns)
    {
        var (n, h) = (names, hiddenNames);
        var text = Write(value, "", columns, isKey: true).Text;
        (names, hiddenNames) = (n, h);
        return text;
    }

    static string Paired(Written part, bool isLoose) => isLoose ? $"({part.Text})" : part.Text;

    /// <summary>A value as a formula writes it.</summary>
    /// <param name="value">The value.</param>
    /// <param name="row">The name of the row it is worked out for.</param>
    /// <param name="columns">The columns there are.</param>
    /// <param name="aggregates">Values of whole groups that are columns already, by their keys.</param>
    /// <param name="isKey">Whether only the text counts, not what it can be used for.</param>
    /// <param name="within">What writes the values in it.</param>
    Written Write(SqlValue value, string row, List<Column> columns, Dictionary<string, Column>? aggregates = null, bool isKey = false, Func<SqlValue, string, Written>? within = null)
    {
        Written Part(SqlValue part) => within != null ? within(part, row) : Write(part, row, columns, aggregates, isKey);
        string Bound(SqlValue part, Level least) => Part(part) is var written && written.Level < least ? $"({written.Text})" : written.Text;

        switch (value)
        {
            case SqlColumn column:
                var found = Found(column, columns);
                return new(row + Field(found.Inner), Level.Whole, found.Type);
            case SqlConstant constant:
                return new(constant.Text, Level.Whole, constant.Type);
            case SqlPair { Sign: "and" or "or" } both:
                var level = both.Sign == "and" ? Level.And : Level.Or;
                return new($"{Bound(both.Left, level)} {both.Sign} {Bound(both.Right, level)}", level, MType.Logical);
            case SqlPair { Sign: "=" } same:
                return new($"Value.NullableEquals({Part(same.Left).Text}, {Part(same.Right).Text})", Level.Whole, MType.Logical);
            case SqlPair { Sign: "case" } same:
                return new($"Value.Equals({Part(same.Left).Text}, {Part(same.Right).Text})", Level.Whole, MType.Logical);
            case SqlPair { Sign: "<>" } other:
                return new($"not Value.NullableEquals({Part(other.Left).Text}, {Part(other.Right).Text})", Level.Loose, MType.Logical);
            case SqlPair { Sign: "<" or ">" or "<=" or ">=" } compared:
                return new($"{Bound(compared.Left, Level.Sum)} {compared.Sign} {Bound(compared.Right, Level.Sum)}", Level.Equal, MType.Logical);
            case SqlPair { Sign: "like" } like:
                return new(Like(Part(like.Left).Text, like.Right), Level.Whole, MType.Logical);
            case SqlPair { Sign: "%" } rest:
                return new($"Number.Mod({Part(rest.Left).Text}, {Part(rest.Right).Text})", Level.Whole, Common(Part(rest.Left).Type, Part(rest.Right).Type));
            case SqlPair pair:
                var (left, right) = (Part(pair.Left), Part(pair.Right));
                var isText = pair.Sign == "||" || pair.Sign == "+" && (left.Type.Base == MTypeBase.Text || right.Type.Base == MTypeBase.Text);
                var own = pair.Sign is "*" or "/" ? Level.Product : Level.Sum;
                return new($"{Paired(left, left.Level < own)} {(isText ? "&" : pair.Sign)} {Paired(right, right.Level <= own)}", own, isText ? left.Type.IsNullable || right.Type.IsNullable ? MType.Text.Nullable : MType.Text : Common(left.Type, right.Type));
            case SqlSingle { Sign: "not" } not:
                return new("not " + Bound(not.Value, Level.Whole), Level.Loose, MType.Logical);
            case SqlSingle { Sign: "-" } minus:
                return new("- " + Bound(minus.Value, Level.Sign), Level.Sign, Part(minus.Value).Type);
            case SqlSingle { } null_:
                return new($"{Bound(null_.Value, Level.Sum)} {(null_.Sign == "is null" ? "=" : "<>")} null", Level.Equal, MType.Logical);
            case SqlList list:
                return new($"List.Contains({List(list.Among.Select(a => Part(a).Text))}, {Part(list.Value).Text})", Level.Whole, MType.Logical);
            case SqlAmong among:
                var (steps, results) = Select(among.Query);
                if (results.Count != 1 || among.Query.Others.Count > 0)
                    throw new SqlSyntax.Refused("a query in brackets has one column here");
                return new($"List.Contains(Table.Column({steps.Nested()}, {Text(results[0].Inner)}), {Part(among.Value).Text})", Level.Whole, MType.Logical);
            case SqlCase cases:
                var text = new StringBuilder();
                foreach (var (when, then) in cases.Cases)
                    text.Append("if ").Append(Part(when).Text).Append(" then ").Append(Part(then).Text).Append(" else ");
                var otherwise = cases.Otherwise is { } given ? Part(given) : new Written("null", Level.Whole, MType.None.Nullable);
                return new(text.Append(otherwise.Text).ToString(), Level.Loose, cases.Cases.Aggregate(otherwise.Type, (type, c) => Common(type, Part(c.Then).Type)));
        }
        var call = (SqlCall)value;
        if (Aggregates.Contains(call.Name))
        {
            var key = $"{call.Name}({(call.IsDistinct ? "distinct " : "")}{string.Join(", ", call.Arguments.Select(a => Key(a, [])))})";
            if (isKey)
                return new(key, Level.Whole, MType.Any);
            return aggregates != null && aggregates.TryGetValue(key, out var known) ? new(row + Field(known.Inner), Level.Whole, known.Type) : throw new SqlSyntax.Refused($"\"{call.Name}\" is a value of all rows, which there is none of here");
        }
        return Called(call, [.. call.Arguments.Select(Part)]);
    }

    /// <summary>A pattern as the functions of texts have it: "%" at its ends stands for any text.</summary>
    static string Like(string text, SqlValue pattern)
    {
        if (pattern is SqlConstant { Value: MText { Text: var sought } })
        {
            var (isOpenBefore, isOpenAfter) = (sought.StartsWith('%'), sought.Length > 1 && sought.EndsWith('%'));
            var middle = sought[(isOpenBefore ? 1 : 0)..^(isOpenAfter ? 1 : 0)];
            if (middle.IndexOfAny(['%', '_', '[']) < 0)
                return isOpenBefore && isOpenAfter ? $"Text.Contains({text}, {Text(middle)})" : isOpenBefore ? $"Text.EndsWith({text}, {Text(middle)})" : isOpenAfter ? $"Text.StartsWith({text}, {Text(middle)})" : $"Value.NullableEquals({text}, {Text(middle)})";
        }
        throw new SqlSyntax.Refused("\"like\" takes a text with \"%\" at its ends only");
    }

    static Written Called(SqlCall call, List<Written> given)
    {
        // A root is one whether or not there is a number to draw it of; what keeps to the kind of its number keeps all of its type (measured).
        MType Named(string name) => As(MType.Named[name + ".Type"], given[0].Type);
        MType Real() => MType.Named["Double.Type"];
        MType Kept() => given[0].Type.NonNullable.Name?.Contains('.') == true ? given[0].Type : Named("Double");
        MType Texts() => As(MType.Text, given[0].Type);
        Written Of(string function, MType type, params ReadOnlySpan<string> more)
        {
            var arguments = given.Select(g => g.Text).ToList();
            foreach (var one in more)
                arguments.Add(one);
            return new($"{function}({string.Join(", ", arguments)})", Level.Whole, type);
        }
        Written? made = (call.Name, given.Count) switch
        {
            ("upper", 1) => Of("Text.Upper", Texts()),
            ("lower", 1) => Of("Text.Lower", Texts()),
            ("len", 1) => Of("Text.Length", Texts()),
            ("ltrim", 1) => Of("Text.TrimStart", Texts(), "\" \""),
            ("rtrim", 1) => Of("Text.TrimEnd", Texts(), "\" \""),
            ("trim", 1) => Of("Text.Trim", Texts(), "\" \""),
            ("left", 2) => Of("Text.Start", Texts()),
            ("right", 2) => Of("Text.End", Texts()),
            ("substring", 3) => new($"Text.Middle({given[0].Text}, {Paired(given[1], given[1].Level < Level.Sum)} - 1, {given[2].Text})", Level.Whole, Texts()),
            ("replace", 3) => Of("Text.Replace", Texts()),
            ("concat", > 1) => new(string.Join(" & ", given.Select(g => Paired(g, g.Level < Level.Sum))), Level.Sum, given.Exists(g => g.Type.IsNullable) ? MType.Text.Nullable : MType.Text),
            ("abs", 1) => Of("Number.Abs", given[0].Type),
            ("floor", 1) => Of("Number.RoundDown", given[0].Type),
            ("ceiling", 1) => Of("Number.RoundUp", given[0].Type),
            ("power", 2) => Of("Number.Power", given[0].Type),
            ("round", 1 or 2) => Of("Number.Round", Kept()),
            ("sqrt", 1) => Of("Number.Sqrt", Real()),
            ("sign", 1) => Of("Number.Sign", Kept()),
            ("exp", 1) => Of("Number.Exp", Real()),
            ("log", 1 or 2) => Of("Number.Log", Real()),
            ("log10", 1) => Of("Number.Log10", Real()),
            ("year", 1) => Of("Date.Year", Named("Int32")),
            ("month", 1) => Of("Date.Month", Named("Int32")),
            ("day", 1) => Of("Date.Day", Named("Int32")),
            ("getdate", 0) => Of("DateTime.LocalNow", MType.DateTime),
            ("isnull", 2) => new($"if {Paired(given[0], given[0].Level < Level.Sum)} = null then {given[1].Text} else {given[0].Text}", Level.Loose, As(given[0].Type.NonNullable, given[1].Type)),
            ("nullif", 2) => new($"if Value.Equals({given[0].Text}, {given[1].Text}) then null else {given[0].Text}", Level.Loose, given[0].Type.Nullable),
            ("coalesce", > 1) => new(string.Concat(given.Take(given.Count - 1).Select(g => $"if {Paired(g, g.Level < Level.Sum)} <> null then {g.Text} else ")) + given[^1].Text, Level.Loose, given[0].Type),
            ("cast", 1) => Cast(given[0], call.Type!, call.Length),
            _ => null,
        };
        return made ?? throw new SqlSyntax.Refused($"\"{call.Name}\" with {given.Count} values is no function that is known");
    }

    static Written Cast(Written value, string type, int? length)
    {
        var name = type switch
        {
            "char" or "nchar" or "varchar" or "nvarchar" or "text" or "ntext" => "Text",
            "bit" => "Logical", "tinyint" => "Int8", "smallint" => "Int16", "int" or "integer" => "Int32", "bigint" => "Int64",
            "decimal" or "numeric" => "Decimal", "money" or "smallmoney" => "Currency", "float" => "Double", "real" => "Single",
            "date" => "Date", "time" => "Time", "datetime" or "datetime2" or "smalldatetime" => "DateTime", "datetimeoffset" => "DateTimeZone",
            _ => throw new SqlSyntax.Refused($"\"{type}\" is no type that is known"),
        };
        var text = $"{name}.From({value.Text})";
        return name == "Text" ? new(length is { } most ? $"Text.Start({text}, {most})" : text, Level.Whole, As(MType.Text, value.Type))
            : new(text, Level.Whole, As(name switch { "Logical" => MType.Logical, "Date" => MType.Date, "Time" => MType.Time, "DateTime" => MType.DateTime, "DateTimeZone" => MType.DateTimeZone, _ => MType.Named[name + ".Type"] }, value.Type));
    }

    /// <summary>
    /// The type of what is worked out of two values: that of the first, unless only the second is one with a fraction (measured).
    /// </summary>
    static MType Common(MType left, MType right)
    {
        var type = HasFraction(right) && !HasFraction(left) || left.Base == MTypeBase.None ? right : left;
        return left.IsNullable || right.IsNullable ? type.Nullable : type;

        static bool HasFraction(MType type) => type.NonNullable.Name is "Decimal.Type" or "Double.Type" or "Single.Type" or "Currency.Type";
    }

    /// <summary>A type that has null where that of the value it is made of has it.</summary>
    static MType As(MType type, MType of) => of.IsNullable ? type.Nullable : type;

    static string TypeText(MType type) => type.Name is { } name && name.Contains('.') && !type.IsNullable ? name : "type " + MWriter.TypeText(type);
}
