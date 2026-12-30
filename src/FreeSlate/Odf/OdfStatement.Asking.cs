using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

/// <summary>The database a statement is written for: a few things mean something else in each.</summary>
enum OdfDialect
{
    /// <summary>HSQLDB 1.8, with texts in the order of a collation.</summary>
    Hsql,
    /// <summary>HSQLDB 1.8 without one: texts stand by the numbers of their letters.</summary>
    HsqlPlain,
    /// <summary>Firebird 3.</summary>
    Firebird,
}

/// <summary>What statements are asked of.</summary>
/// <param name="named">The rows of a table, a view or a query by its name; the second value says whether it stood in quotation marks.</param>
/// <param name="dialect">The language of the database.</param>
/// <param name="parameter">The values of the parameters a statement names.</param>
/// <param name="culture">The culture of the names of months and days.</param>
sealed class OdfAsking(Func<string, bool, DatabaseRows?> named, OdfDialect dialect, Func<string, object?> parameter, Xlsx.Culture culture)
{
    public OdfDialect Dialect => dialect;

    public Xlsx.Culture Culture => culture;

    public DateTime Now { get; } = DateTime.Now;

    public DatabaseRows? Named(string name, bool quoted) => named(name, quoted);

    public object? Parameter(string name) => parameter(name);

    /// <summary>The names of statements that stand before the one asked (WITH), the last ones first.</summary>
    public Stack<(string Name, DatabaseRows Rows)> Before { get; } = new();

    /// <summary>How deep statements ask others.</summary>
    public int Depth { get; set; }

    /// <summary>What its work is counted with where it is one of many that are asked for the same thing; null for one that stands for itself.</summary>
    public OdfAsking? Within { get; init; }

    long steps, held;

    /// <summary>Counts what is worked out, so that a statement that puts everything with everything ends.</summary>
    /// <exception cref="FormatException">It is too much.</exception>
    public void Step(long count = 1)
    {
        if ((steps += count) > 200_000_000)
            throw new FormatException("The statement puts too many rows together.");
        Within?.Step(count);
    }

    /// <summary>Counts the values of rows that are made of others and kept, so that a statement does not take all the memory there is.</summary>
    /// <exception cref="FormatException">They are too many.</exception>
    public void Hold(int values)
    {
        if ((held += values) > 60_000_000)
            throw new FormatException("The statement puts too many rows together.");
    }
}

// What a statement answers.
sealed partial class OdfStatement
{
    /// <summary>The columns rows have while a statement is worked out, each with the name of its table.</summary>
    sealed class Head
    {
        public List<(string? Table, DatabaseColumn Column)> Columns { get; } = [];

        /// <summary>The place of a column; -1 for none.</summary>
        /// <param name="name">Its name, with that of its table where one is said.</param>
        /// <param name="anywhere">Whether it may be one of another table where the one said has none.</param>
        public int Find(Named name, bool anywhere = false)
        {
            for (var pass = 0; pass < (anywhere && name.Table != null ? 4 : 3); pass++)
            {
                // As it stands; in capitals, which is what a name without quotation marks means; whatever the size of the letters; and whatever its table.
                if (pass == 1 && name.Quoted)
                    continue;
                for (var i = 0; i < Columns.Count; i++)
                {
                    var (table, column) = Columns[i];
                    var comparison = pass == 0 ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
                    if (string.Equals(column.Name, pass == 1 ? name.Name.ToUpperInvariant() : name.Name, pass == 1 ? StringComparison.Ordinal : comparison)
                        && (name.Table == null || pass == 3 || string.Equals(table, name.Table, pass == 1 ? StringComparison.OrdinalIgnoreCase : comparison)))
                        return i;
                }
            }
            return -1;
        }
    }

    /// <summary>The row a statement is at, with that of the statement around it.</summary>
    sealed class Scope(Head head, Scope? outer)
    {
        public Head Head => head;
        public Scope? Outer => outer;
        public int Level { get; } = outer == null ? 0 : outer.Level + 1;
        public object?[] Row { get; set; } = [];

        /// <summary>The rows of the group, where the statement has groups.</summary>
        public List<object?[]>? Group { get; set; }
    }

    /// <summary>Asks a statement.</summary>
    /// <exception cref="FormatException">It can not be read or worked out: a table is not there, a number is divided by zero.</exception>
    public static DatabaseRows Ask(string statement, OdfAsking asking)
    {
        var question = Parse(statement).question;
        var rows = new Worker(asking).Answer(question, null);
        rows.IsOrdered = question.Orders.Count > 0;
        return rows;
    }

    /// <summary>
    /// Asks a statement for the rows a further condition holds for, in an order that goes before its own: what a form or a report does. Both may also name
    /// columns of its tables it does not ask for.
    /// </summary>
    /// <param name="ordering">The order, which may hang on the columns the statement gives.</param>
    /// <exception cref="FormatException">It can not be read or worked out.</exception>
    public static DatabaseRows Ask(string statement, string? filter, Func<DatabaseRows, string?> ordering, OdfAsking asking)
    {
        var rows = Ask(statement, asking);
        var orders = ordering(rows);
        try
        {
            return Arranged(rows, filter, orders, asking);
        }
        catch (FormatException)
        {
            var question = Parse(statement).question;
            if (question.Both != null || question.Groups.Count > 0 || question.Having != null)
                throw;
            if (!string.IsNullOrWhiteSpace(filter))
                question.Where = question.Where == null ? Condition(filter) : new Pair("AND", question.Where, Condition(filter));
            if (!string.IsNullOrWhiteSpace(orders))
                question.Orders.InsertRange(0, Ordering(orders));
            return new Worker(asking).Answer(question, null);
        }
    }

    /// <summary>
    /// The rows a condition holds for, in the order of others: what a form or a report does with those of its table, query or statement. An order the
    /// statement has itself goes on where the other one says nothing.
    /// </summary>
    public static DatabaseRows Arranged(DatabaseRows rows, string? filter, string? orders, OdfAsking asking)
    {
        if (string.IsNullOrWhiteSpace(filter) && string.IsNullOrWhiteSpace(orders))
            return rows;
        var worker = new Worker(asking);
        var head = new Head();
        head.Columns.AddRange(rows.Columns.Select(c => ((string?)null, c)));
        var scope = new Scope(head, null);
        var kept = rows.Rows.Cast<object?[]>().ToList();
        if (!string.IsNullOrWhiteSpace(filter))
        {
            asking.Step(kept.Count);
            var condition = Condition(filter);
            kept = kept.FindAll(r =>
            {
                scope.Row = r;
                return worker.Truth(condition, scope) == true;
            });
        }
        if (!string.IsNullOrWhiteSpace(orders))
        {
            var ordering = Ordering(orders);
            var keyed = kept.Select(r =>
            {
                scope.Row = r;
                return (Row: r, Keys: ordering.Select(o => worker.Value(o.Of, scope)).ToArray());
            }).ToList();
            kept = [.. worker.Ordered(keyed, k => k.Keys, ordering, stays: rows.IsOrdered).Select(k => k.Row)];
        }
        return new(rows.Columns, kept) { IsOrdered = rows.IsOrdered };
    }

    /// <summary>What a condition says of a single row; null where it can not say.</summary>
    public static bool? Holds(string condition, DatabaseRows rows, int row, OdfAsking asking)
    {
        var head = new Head();
        head.Columns.AddRange(rows.Columns.Select(c => ((string?)null, c)));
        return new Worker(asking).Truth(Condition(condition), new Scope(head, null) { Row = (object?[])rows.Rows[row] });
    }

    /// <summary>Works out the columns of a table's rows that have an expression in place of values; where one can not be read its columns stay empty.</summary>
    public static void Reckon(IReadOnlyList<DatabaseColumn> columns, IReadOnlyList<object?[]> rows, OdfDialect dialect)
    {
        for (var c = 0; c < columns.Count; c++)
        {
            if (columns[c].Formula is not { } formula)
                continue;
            try
            {
                var expression = Condition(formula);
                var worker = new Worker(new OdfAsking((_, _) => null, dialect, _ => null, Xlsx.Culture.Get("en-US")));
                var head = new Head();
                head.Columns.AddRange(columns.Select(k => ((string?)null, k)));
                var scope = new Scope(head, null);
                foreach (var row in rows)
                {
                    scope.Row = row;
                    row[c] = worker.Value(expression, scope) is decimal number && columns[c].Type == DatabaseType.Decimal ? Scaled(number, columns[c].Digits) : worker.Value(expression, scope);
                }
            }
            catch (FormatException)
            {
                foreach (var row in rows)
                    row[c] = null;
            }
        }
    }

    sealed partial class Worker(OdfAsking asking)
    {
        bool Fire => asking.Dialect == OdfDialect.Firebird;

        /// <summary>The outermost statement a column was found in since it was last asked: a statement whose columns are all its own answers alike for every row around it.</summary>
        int lowest = int.MaxValue;

        // ------------------------------------------------ the parts of a statement

        public DatabaseRows Answer(Question question, Scope? outer)
        {
            if (question.Known is { } answer)
                return answer;
            Room();
            if (++asking.Depth > 60)
                throw new FormatException("The statement asks statements that ask it.");
            var (before, known) = (lowest, asking.Before.Count);
            lowest = int.MaxValue;
            try
            {
                foreach (var (name, names, asked) in question.Before)
                {
                    var rows = Answer(asked, outer);
                    asking.Before.Push((name, names.Count == 0 ? rows : new([.. rows.Columns.Select((c, i) => i < names.Count ? c with { Name = names[i] } : c)], (IReadOnlyList<object?[]>)rows.Rows)));
                }
                var result = question.Both != null ? Together(question, outer) : Selected(question, outer);
                if (lowest > (outer?.Level ?? -1))
                    question.Known = result;
                return result;
            }
            finally
            {
                while (asking.Before.Count > known)
                    asking.Before.Pop();
                lowest = Math.Min(lowest, before);
                asking.Depth--;
            }
        }

        /// <summary>The rows of statements put together. Of many the first two lie innermost: they come first, one pair after the other.</summary>
        DatabaseRows Together(Question question, Scope? outer)
        {
            var pairs = new Stack<Question>([question]);
            while (pairs.Peek().Both!.Value.Left is { Both: not null, Before.Count: 0, Known: null } inner)
                pairs.Push(inner);
            var rows = Answer(pairs.Peek().Both!.Value.Left, outer);
            while (pairs.TryPop(out var pair))
                rows = Together(pair, rows, Answer(pair.Both!.Value.Right, outer), outer);
            return rows;
        }

        DatabaseRows Together(Question question, DatabaseRows left, DatabaseRows right, Scope? outer)
        {
            var (kind, all, _, _) = question.Both!.Value;
            if (left.Columns.Count != right.Columns.Count)
                throw new FormatException("The statements put together have not as many columns.");
            var columns = left.Columns.Select((c, i) => c with { Type = Wider(c.Type, right.Columns[i].Type), Digits = Math.Max(c.Digits, right.Columns[i].Digits) }).ToList();
            var (a, b) = ((IReadOnlyList<object?[]>)left.Rows, (IReadOnlyList<object?[]>)right.Rows);
            List<object?[]> rows;
            if (kind == "UNION")
                rows = all ? [.. a, .. b] : Alone([.. a, .. b], columns);
            else
            {
                var others = new HashSet<object?[]>(b, new Same(this, columns));
                rows = Alone([.. a.Where(r => others.Contains(r) == (kind == "INTERSECT"))], columns);
            }
            asking.Step(rows.Count);
            if (question.Orders.Count > 0)
            {
                var head = new Head();
                head.Columns.AddRange(columns.Select(c => ((string?)null, c)));
                var scope = new Scope(head, outer);
                rows = [.. Ordered(rows.ConvertAll(r => (Row: r, Keys: question.Orders.ConvertAll(o => Placed(o.Of, columns.Count) is >= 0 and var place ? r[place] : Of(scope, r, o.Of)).ToArray())), k => k.Keys, question.Orders).Select(k => k.Row)];
            }
            return new(columns, Cut(rows, question, outer));
        }

        object? Of(Scope scope, object?[] row, Node node)
        {
            scope.Row = row;
            return Value(node, scope);
        }

        /// <summary>The place of a column that an order names by its number, from 0; -1 for any other.</summary>
        static int Placed(Node node, int count) => node is Constant { Type: DatabaseType.Whole, Value: decimal number } && number >= 1 && number <= count ? (int)number - 1 : -1;

        List<object?[]> Cut(List<object?[]> rows, Question question, Scope? outer)
        {
            int? Count(Node? node) => node == null ? null : Number(Value(node, outer ?? new Scope(new Head(), null))) is { } number ? (int)Math.Clamp(ToDouble(number), 0, int.MaxValue) : null;
            if (Count(question.Skip) is > 0 and var skipped)
                rows = [.. rows.Skip(skipped)];
            return Count(question.Take) is { } taken && taken < rows.Count ? rows[..taken] : rows;
        }

        DatabaseRows Selected(Question question, Scope? outer)
        {
            // What the condition says of two tables together brings them together quicker than every row with every other.
            var conditions = new List<Node>();
            Conditions(question.Where, conditions);
            var (head, rows) = (new Head(), new List<object?[]> { Array.Empty<object?>() });
            foreach (var source in question.From)
            {
                var (next, others) = Sourced(source, outer);
                (head, rows) = head.Columns.Count == 0 && rows.Count == 1 ? (next, others) : Joined(head, rows, next, others, "INNER", null, conditions, outer);
            }
            var scope = new Scope(head, outer);
            if (question.Where != null)
            {
                asking.Step(rows.Count);
                rows = rows.FindAll(r =>
                {
                    scope.Row = r;
                    return Truth(question.Where, scope) == true;
                });
            }
            // The columns that are asked for, those of a star one by one.
            var shown = new List<(Node Of, DatabaseColumn Column)>();
            foreach (var column in question.Columns)
            {
                if (column.Of != null)
                {
                    var (type, digits, length, kind) = Described(column.Of, scope);
                    var named = column.Of as Named;
                    var own = named != null ? Found(named, scope)?.Column : null;
                    shown.Add((column.Of, own != null ? own with { Name = column.Alias ?? own.Name } : new DatabaseColumn(column.Alias ?? Called(column.Of, scope), type, digits, length) { Kind = kind }));
                    continue;
                }
                var before = shown.Count;
                for (var i = 0; i < head.Columns.Count; i++)
                {
                    if (column.Table == null || string.Equals(head.Columns[i].Table, column.Table, StringComparison.OrdinalIgnoreCase))
                        shown.Add((new Named(null, head.Columns[i].Column.Name, true) { Head = head, Index = i }, head.Columns[i].Column));
                }
                if (shown.Count == before && column.Table != null)
                    throw new FormatException($"There is no table \"{column.Table}\" in the statement.");
            }
            var kept = new List<(object?[] Values, object?[] Row, List<object?[]>? Group)>();
            if (question.Groups.Count > 0 || question.Having != null || shown.Exists(s => Aggregates(s.Of)) || question.Orders.Exists(o => Aggregates(o.Of)))
            {
                foreach (var group in Grouped(question.Groups, rows, shown, scope))
                {
                    scope.Group = group;
                    scope.Row = group.Count > 0 ? group[0] : new object?[head.Columns.Count];
                    if (question.Having == null || Truth(question.Having, scope) == true)
                        kept.Add(([.. shown.Select(s => Bare(s.Of, scope))], scope.Row, group));
                    scope.Group = null;
                }
            }
            else
            {
                asking.Step(rows.Count);
                foreach (var row in rows)
                {
                    scope.Row = row;
                    kept.Add(([.. shown.Select(s => Bare(s.Of, scope))], row, null));
                }
            }
            var columns = shown.ConvertAll(s => s.Column);
            if (question.Distinct)
            {
                var seen = new HashSet<object?[]>(new Same(this, columns));
                kept = kept.FindAll(k => seen.Add(k.Values));
                // The rows that are alike are found by ordering them, and stay in that order.
                kept = Ordered(kept, k => k.Values, [.. columns.Select(c => new Order(new Constant(null, c.Type), false, null))]);
            }
            if (question.Orders.Count > 0)
            {
                var keyed = kept.ConvertAll(k =>
                {
                    (scope.Row, scope.Group) = (k.Row, k.Group);
                    return (Kept: k, Keys: question.Orders.ConvertAll(o =>
                    {
                        if (Placed(o.Of, shown.Count) is >= 0 and var place || o.Of is Named { Table: null } name && (place = columns.FindIndex(c => c.Name == (name.Quoted ? name.Name : name.Name.ToUpperInvariant()))) >= 0)
                            return k.Values[place];
                        return Value(o.Of, scope);
                    }).ToArray());
                });
                scope.Group = null;
                kept = Ordered(keyed, k => k.Keys, question.Orders).ConvertAll(k => k.Kept);
            }
            return new(columns, Cut(kept.ConvertAll(k => k.Values), question, outer));
        }

        /// <summary>The name the database gives a column that is worked out and has none said.</summary>
        string Called(Node node, Scope scope)
        {
            if (Fire)
            {
                return node switch
                {
                    Pair { Sign: "+" } => "ADD", Pair { Sign: "-" } => "SUBTRACT", Pair { Sign: "*" } => "MULTIPLY", Pair { Sign: "/" } => "DIVIDE", Pair { Sign: "||" } => "CONCATENATION", Constant => "CONSTANT", Cast => "CAST",
                    Case or Call { Name: "IIF" or "NULLIF" } => "CASE", Call { Name: "CHARACTER_LENGTH" } => "CHAR_LENGTH", Call call => call.Name, _ => "",
                };
            }
            // A name is made of what is worked out only as far as a person could have written it.
            string? Written(Node of, int level = 0) => level > MaxDepth ? null : of switch
            {
                Named name when Found(name, scope) is var (depth, index, column) && depth == 0 => (scope.Head.Columns[index].Table is { } table ? NameText(table) + "." : "") + NameText(column.Name),
                Constant constant => ValueText(constant.Value), Pair { Sign: "+" or "-" or "*" or "/" } pair when Written(pair.Left, level + 1) is { } left && Written(pair.Right, level + 1) is { } right => $"({left}{pair.Sign}{right})", _ => null,
            };
            return node is Call { IsAggregate: true } asked ? $" {asked.Name}({(asked.Arguments.Count == 0 ? "*" : Written(asked.Arguments[0]) ?? "")})" : "";
        }

        static void Conditions(Node? node, List<Node> to)
        {
            for (; node is Pair { Sign: "AND" } both; node = both.Left)
                Conditions(both.Right, to);
            if (node != null)
                to.Add(node);
        }

        (Head Head, List<object?[]> Rows) Sourced(Source source, Scope? outer)
        {
            Room();
            var head = new Head();
            switch (source)
            {
                case Join join:
                    var (left, lefts) = Sourced(join.Left, outer);
                    var (right, rights) = Sourced(join.Right, outer);
                    var on = join.On;
                    if (join.Using is { } alike)
                    {
                        foreach (var name in alike.Count > 0 ? alike : [.. left.Columns.Select(c => c.Column.Name).Where(n => right.Columns.Exists(r => r.Column.Name == n))])
                        {
                            var named = new Named(null, name, true);
                            var (one, other) = (left.Find(named), right.Find(named));
                            if (one < 0 || other < 0)
                                throw new FormatException($"The tables have no column \"{name}\" both.");
                            Node same = new Pair("=", new Named(null, name, true) { Index = one, Head = left }, new Named(null, name, true) { Index = other, Head = right });
                            on = on == null ? same : new Pair("AND", on, same);
                        }
                    }
                    var said = new List<Node>();
                    Conditions(on, said);
                    return Joined(left, lefts, right, rights, join.Kind, on, said, outer);
                case AskedSource asked:
                    var answer = Answer(asked.Asked, outer);
                    head.Columns.AddRange(answer.Columns.Select((c, i) => (asked.Alias, i < asked.Names.Count ? c with { Name = asked.Names[i] } : c)));
                    return (head, [.. (IReadOnlyList<object?[]>)answer.Rows]);
                default:
                    var table = (TableSource)source;
                    var rows = Tabled(table);
                    head.Columns.AddRange(rows.Columns.Select(c => ((string?)(table.Alias ?? table.Name), c)));
                    return (head, [.. (IReadOnlyList<object?[]>)rows.Rows]);
            }
        }

        DatabaseRows Tabled(TableSource table)
        {
            foreach (var (name, rows) in asking.Before)
            {
                if (name.Equals(table.Name, StringComparison.OrdinalIgnoreCase))
                    return rows;
            }
            // Firebird's table for statements that ask none: it has one row.
            if (Fire && table.Name == "RDB$DATABASE")
                return new([], [Array.Empty<object?>()]);
            return asking.Named(table.Name, table.Quoted) ?? throw new FormatException($"There is no table or query \"{table.Name}\".");
        }

        /// <summary>The rows of two tables together that a condition holds for, and by the kind of the join those of one without a partner.</summary>
        /// <param name="said">What the conditions around it say, for finding columns that must be alike.</param>
        (Head, List<object?[]>) Joined(Head left, List<object?[]> lefts, Head right, List<object?[]> rights, string kind, Node? on, List<Node> said, Scope? outer)
        {
            var head = new Head();
            head.Columns.AddRange(left.Columns);
            head.Columns.AddRange(right.Columns);
            var alike = new List<(int Left, int Right)>();
            foreach (var node in said)
            {
                if (node is not Pair { Sign: "=", Left: Named one, Right: Named other })
                    continue;
                // In which of the two a column is: one both have by its bare name is left to the condition.
                (int Left, int Right) Places(Named name) => ReferenceEquals(name.Head, left) ? (name.Index, -1) : ReferenceEquals(name.Head, right) ? (-1, name.Index) : (left.Find(name), right.Find(name));
                var (first, second) = (Places(one), Places(other));
                if (first.Left < 0)
                    (first, second) = (second, first);
                if (first is ( >= 0, < 0) && second is ( < 0, >= 0) && Hashed(left.Columns[first.Left].Column) is { } kindOfLeft && kindOfLeft == Hashed(right.Columns[second.Right].Column))
                    alike.Add((first.Left, second.Right));
            }
            // The names a condition of its own was made with stand for columns of the two: they are found anew by their places.
            if (on != null)
                on = Settled(on, left, right);
            var result = new List<object?[]>();
            var scope = new Scope(head, outer);
            var paired = kind is "RIGHT" or "FULL" ? new bool[rights.Count] : null;
            var found = alike.Count > 0 ? new Dictionary<object?[], List<int>>(new Same(this)) : null;
            for (var i = 0; found != null && i < rights.Count; i++)
            {
                var key = alike.ConvertAll(a => rights[i][a.Right]).ToArray();
                if (Array.IndexOf(key, null) >= 0)
                    continue;
                if (!found.TryGetValue(key, out var places))
                    found[key] = places = [];
                places.Add(i);
            }
            var both = new object?[head.Columns.Count];
            foreach (var row in lefts)
            {
                var any = false;
                row.CopyTo(both, 0);
                void Put(int i)
                {
                    asking.Step();
                    rights[i].CopyTo(both, row.Length);
                    scope.Row = both;
                    if (on != null && Truth(on, scope) != true)
                        return;
                    asking.Hold(both.Length);
                    result.Add([.. both]);
                    any = true;
                    if (paired != null)
                        paired[i] = true;
                }
                if (found != null)
                {
                    var key = alike.ConvertAll(a => row[a.Left]).ToArray();
                    if (Array.IndexOf(key, null) < 0 && found.TryGetValue(key, out var places))
                        places.ForEach(Put);
                }
                else
                {
                    for (var i = 0; i < rights.Count; i++)
                        Put(i);
                }
                if (!any && kind is "LEFT" or "FULL")
                {
                    asking.Hold(both.Length);
                    result.Add([.. row, .. new object?[right.Columns.Count]]);
                }
            }
            for (var i = 0; paired != null && i < rights.Count; i++)
            {
                if (!paired[i])
                    result.Add([.. new object?[left.Columns.Count], .. rights[i]]);
            }
            return (head, result);
        }

        /// <summary>A condition whose columns were already found in one of two tables, for the rows of both.</summary>
        static Node Settled(Node on, Head left, Head right)
        {
            Room();
            return on switch
            {
                Pair { Sign: "AND" } both => new Pair("AND", Settled(both.Left, left, right), Settled(both.Right, left, right)),
                Pair { Sign: "=", Left: Named one, Right: Named other } when ReferenceEquals(one.Head, left) && ReferenceEquals(other.Head, right) => new Pair("=", new Placing(one.Index), new Placing(left.Columns.Count + other.Index)),
                _ => on,
            };
        }

        /// <summary>What a column's values may be found by: numbers, texts, days ...; null where values of one type may be alike without looking so.</summary>
        static string? Hashed(DatabaseColumn column) => column.Type switch
        {
            DatabaseType.Whole or DatabaseType.Decimal or DatabaseType.Real => "number", DatabaseType.Text when !IgnoresSize(column.Kind) => "text", DatabaseType.Date or DatabaseType.Moment => "day", DatabaseType.Time => "time", _ => null,
        };

        static bool IgnoresSize(string kind) => kind == "VARCHAR_IGNORECASE";

        /// <summary>The rows of each group. Without a column to group by all rows are one, even none at all.</summary>
        List<List<object?[]>> Grouped(List<Node> by, List<object?[]> rows, List<(Node Of, DatabaseColumn Column)> shown, Scope scope)
        {
            if (by.Count == 0)
                return [rows];
            // A column of the answer may be named by its number or by its other name.
            var nodes = by.ConvertAll(n => Placed(n, shown.Count) is >= 0 and var place ? shown[place].Of
                : n is Named { Table: null } name && scope.Head.Find(name) < 0 && shown.FindIndex(s => s.Column.Name == name.Name) is >= 0 and var other ? shown[other].Of : n);
            var (groups, order) = (new Dictionary<object?[], List<object?[]>>(new Same(this)), new List<(object?[] Keys, List<object?[]> Rows)>());
            asking.Step(rows.Count);
            foreach (var row in rows)
            {
                scope.Row = row;
                var key = nodes.ConvertAll(n => Value(n, scope)).ToArray();
                if (!groups.TryGetValue(key, out var group))
                    order.Add((key, groups[key] = group = []));
                group.Add(row);
            }
            // Firebird finds them by ordering; HSQLDB has them as they come.
            return Fire ? Ordered(order, o => o.Keys, [.. nodes.Select(n => new Order(n, false, null))]).ConvertAll(o => o.Rows) : order.ConvertAll(o => o.Rows);
        }

        static bool Aggregates(Node? node)
        {
            Room();
            return node switch
            {
                Call call => call.IsAggregate || call.Arguments.Exists(Aggregates), Pair pair => Aggregates(pair.Left) || Aggregates(pair.Right), Signed signed => Aggregates(signed.Of), Cast cast => Aggregates(cast.Of),
                Case cased => Aggregates(cased.Of) || Aggregates(cased.Else) || cased.Parts.Exists(p => Aggregates(p.When) || Aggregates(p.Then)), Being being => Aggregates(being.Of) || Aggregates(being.Other),
                Between between => Aggregates(between.Of) || Aggregates(between.From) || Aggregates(between.To), Among among => Aggregates(among.Of), Like like => Aggregates(like.Of), _ => false,
            };
        }

        /// <summary>The rows once each, in their order: that is how both databases find those that are alike.</summary>
        List<object?[]> Alone(List<object?[]> rows, List<DatabaseColumn> columns)
        {
            var seen = new HashSet<object?[]>(new Same(this, columns));
            return Ordered(rows.FindAll(seen.Add), r => r, [.. columns.Select(c => new Order(new Constant(null, c.Type), false, null))]);
        }

        /// <summary>
        /// Puts rows into an order: nothing comes before everything. What is alike stays as it was in Firebird; HSQLDB turns it round, but for the two of
        /// a pair where the rows are even in number (measured): the last of them come first.
        /// </summary>
        /// <param name="stays">Whether what is alike stays as it was in any case.</param>
        public List<T> Ordered<T>(List<T> rows, Func<T, object?[]> keys, List<Order> orders, bool stays = false)
        {
            var sorted = rows.Select((r, i) => (Row: r, Keys: keys(r).Select(k => k is string text && asking.Dialect == OdfDialect.Hsql ? OdfCollation.Of(text) : k).ToArray(), Place: i)).ToArray();
            asking.Step(rows.Count);
            Array.Sort(sorted, (a, b) =>
            {
                for (var i = 0; i < orders.Count; i++)
                {
                    var (one, other, order) = (a.Keys[i], b.Keys[i], orders[i]);
                    if (one == null || other == null)
                    {
                        if (one == null && other == null)
                            continue;
                        return (one == null) == (order.NothingFirst ?? !order.Descending) ? -1 : 1;
                    }
                    var result = one is OdfCollation.Key key && other is OdfCollation.Key second ? key.CompareTo(second) : Compared(one, other) ?? 0;
                    if (result != 0)
                        return order.Descending ? -result : result;
                }
                return stays || Fire || sorted.Length % 2 == 0 && a.Place / 2 == b.Place / 2 ? a.Place.CompareTo(b.Place) : b.Place.CompareTo(a.Place);
            });
            return [.. sorted.Select(s => s.Row)];
        }

        /// <summary>Tells rows apart by their values: nothing is like nothing here, and texts of a column that ignores the size of letters are alike without it.</summary>
        sealed class Same(Worker worker, List<DatabaseColumn>? columns = null) : IEqualityComparer<object?[]>
        {
            readonly bool[]? ignoring = columns != null && columns.Exists(c => IgnoresSize(c.Kind)) ? [.. columns.Select(c => IgnoresSize(c.Kind))] : null;

            public bool Equals(object?[]? a, object?[]? b)
            {
                for (var i = 0; i < a!.Length; i++)
                {
                    if (a[i] is not { } one || b![i] is not { } other)
                    {
                        if (a[i] != b![i])
                            return false;
                    }
                    else if (worker.Compared(one, other, ignoring?[i] == true) != 0)
                        return false;
                }
                return true;
            }

            public int GetHashCode(object?[] row)
            {
                var hash = new HashCode();
                for (var i = 0; i < row.Length; i++)
                    hash.Add(worker.Hash(row[i], ignoring?[i] == true));
                return hash.ToHashCode();
            }
        }

        int Hash(object? value, bool ignoring) => value switch
        {
            null => 0, string text => (ignoring ? text.ToUpperInvariant() : Fire ? text.TrimEnd(' ') : text).GetHashCode(StringComparison.Ordinal), decimal number => ((double)number).GetHashCode(),
            double real => (real == 0 ? 0.0 : real).GetHashCode(), bool logical => (logical ? 1.0 : 0.0).GetHashCode(), byte[] bytes => bytes.Length, _ => value.GetHashCode(),
        };
    }

    /// <summary>A column by its place alone.</summary>
    sealed class Placing(int index) : Node
    {
        public int Index => index;
    }
}
