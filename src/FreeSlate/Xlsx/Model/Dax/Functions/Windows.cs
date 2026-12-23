namespace FreeSlate.Xlsx.Model.Dax;

static partial class DaxFunctions
{
    /// <summary>INDEX, OFFSET, WINDOW, RANK and ROWNUMBER: written from their documentation, the engine in Excel does not know them.</summary>
    static void AddWindows(Dictionary<string, DaxFunction> all)
    {
        const string rest = ", [a relation], [a order_by], [a blanks], [a partition_by], [a match_by], [a reset]";
        all.Table("INDEX", "i position" + rest, (b, call) =>
        {
            Required(call, 0, "a position");
            return new IndexNode(b.Scalar(call.Arguments[0]!, DaxType.Whole), b.Arrange(WindowCall.Of(b, call, 1), WindowKind.Part));
        }, true, true);
        all.Table("OFFSET", "i delta" + rest, (b, call) =>
        {
            Required(call, 0, "a number of rows");
            return new OffsetNode(b.Scalar(call.Arguments[0]!, DaxType.Whole), b.Arrange(WindowCall.Of(b, call, 1), WindowKind.Row));
        }, true, true);
        all.Table("WINDOW", "i from, [a from_type], i to, [a to_type]" + rest, (b, call) =>
        {
            var at = 0;
            var (from, fromRow) = Edge("the row it starts with");
            var (to, toRow) = Edge("the row it ends with");
            return new WindowNode(from, fromRow, to, toRow, b.Arrange(WindowCall.Of(b, call, at), fromRow || toRow ? WindowKind.Row : WindowKind.Part));

            // A number, and behind it whether it is counted from the row at hand; what is left out is REL.
            (ScalarNode At, bool ByRow) Edge(string what)
            {
                Required(call, at, what);
                var number = b.Scalar(call.Arguments[at++]!, DaxType.Whole);
                if (at >= call.Arguments.Length || call.Arguments[at] is { } next && b.Word(next) is not ("ABS" or "REL"))
                    return (number, true);
                return (number, b.Word(call.Arguments[at++]) != "ABS");
            }
        }, true, true);
        all.Special("RANK", "[a ties]" + rest, (b, call) =>
        {
            var ties = call.Arguments.Length > 0 ? b.Word(call.Arguments[0]) : null;
            var from = ties is "DENSE" or "SKIP" || call.Arguments is [null, ..] ? 1 : 0;
            return new PlaceNode(b.Arrange(WindowCall.Of(b, call, from), WindowKind.Rank), ties == "DENSE", false);
        }, true, true);
        all.Special("ROWNUMBER", rest[2..], (b, call) => new PlaceNode(b.Arrange(WindowCall.Of(b, call, 0), WindowKind.Number), false, true), true, true);
        foreach (var name in new[] { "ORDERBY", "PARTITIONBY", "MATCHBY" })
            all.Special(name, "[a expression], ...", (_, call) => throw new DaxException(DaxError.Meaning, $"{call.Name} stands only in INDEX, OFFSET, WINDOW, RANK and ROWNUMBER."), true, true);
    }
}

/// <summary>What a window function looks for, which says by which columns the row at hand is found.</summary>
enum WindowKind : byte
{
    /// <summary>The part it is in: by the columns of PARTITIONBY.</summary>
    Part,

    /// <summary>The row: by all columns of the table that come from the model.</summary>
    Row,

    /// <summary>Its rank, which it shares with those that are the same in all keys.</summary>
    Rank,

    /// <summary>Its number.</summary>
    Number,
}

/// <summary>What stands in the call of a window function behind its own arguments: the table and the clauses, each of which may be missing.</summary>
sealed class WindowCall(CallSyntax call)
{
    public readonly CallSyntax Call = call;
    public Syntax? Table;
    public CallSyntax? OrderBy, PartitionBy, MatchBy;
    public BlankPlace Blanks;

    /// <summary>In the calculation of a visual the words for the axes in the place of a table, and what parts them.</summary>
    public Syntax? Axes, Reset;

    public static WindowCall Of(Binder b, CallSyntax call, int from)
    {
        var read = new WindowCall(call);
        var blanks = false;
        for (var i = from; i < call.Arguments.Length; i++)
        {
            switch (call.Arguments[i])
            {
                case null:
                    break;
                case CallSyntax { Name: var name } clause when name.Equals("ORDERBY", StringComparison.OrdinalIgnoreCase):
                    Take(ref read.OrderBy, clause);
                    break;
                case CallSyntax { Name: var name } clause when name.Equals("PARTITIONBY", StringComparison.OrdinalIgnoreCase):
                    Take(ref read.PartitionBy, clause);
                    break;
                case CallSyntax { Name: var name } clause when name.Equals("MATCHBY", StringComparison.OrdinalIgnoreCase):
                    Take(ref read.MatchBy, clause);
                    break;
                // The words of an order stand for themselves, but where the table is expected one may be a table's name.
                case var word when Blank(b.Word(word)) is { } place && (i > from || b.Store[((NameSyntax)word).Table!] == null):
                    if (blanks)
                        throw Binder.Wrong("Where blanks stand is said twice.", word);
                    (read.Blanks, blanks) = (place, true);
                    break;
                case var word when (IsAxis(b.Word(word)) || IsReset(b.Word(word))) && !b.IsKnown((NameSyntax)word):
                    if (b.Visual == null)
                        throw Binder.Wrong($"{((NameSyntax)word).Table} belongs to the axes of a visual, and here is none.", word);
                    Name(ref IsReset(b.Word(word)) ? ref read.Reset : ref read.Axes, word);
                    break;
                case var reset when b.Visual != null && (reset is NameSyntax { Column: not null } || Number(reset) != null):
                    Name(ref read.Reset, reset);
                    break;
                case var table when read is { Table: null, OrderBy: null, PartitionBy: null, MatchBy: null } && !blanks:
                    read.Table = table;
                    break;
                case var other:
                    throw Binder.Wrong($"{call.Name} takes a table, ORDERBY, where blanks stand, PARTITIONBY and MATCHBY here, in this order.", other);
            }
        }
        return read;

        void Name(ref Syntax? into, Syntax word) => into = into == null ? word : throw Binder.Wrong($"{call.Name} takes one axis and one reset.", word);

        void Take(ref CallSyntax? into, CallSyntax clause) => into = into == null ? clause : throw Binder.Wrong($"{clause.Name} stands here twice.", clause);
    }

    /// <summary>Where a word says that blanks stand.</summary>
    static BlankPlace? Blank(string? word) => word switch { "DEFAULT" or "KEEP" => BlankPlace.Usual, "FIRST" => BlankPlace.First, "LAST" => BlankPlace.Last, _ => null };

    public static bool IsAxis(string? word) => word != null && Array.TrueForAll(word.Split(' '), w => w is "ROWS" or "COLUMNS" or "ROWPAGES");

    static bool IsReset(string? word) => word is "NONE" or "HIGHESTPARENT" or "LOWESTPARENT";

    /// <summary>A whole number that is written out, with or without a minus.</summary>
    public static long? Number(Syntax? syntax) => syntax switch
    {
        ConstantSyntax { Value: { IsBlank: false, Type: ModelType.WholeNumber } value } => value.Whole,
        UnarySyntax { Op: Operator.Minus, Operand: ConstantSyntax { Value: { IsBlank: false, Type: ModelType.WholeNumber } value } } => -value.Whole,
        _ => null,
    };

    /// <summary>The keys of ORDERBY: each a formula, and behind it which way it goes and where its blanks stand.</summary>
    public List<(Syntax Key, bool Descending, BlankPlace Blanks)> Keys(Binder b)
    {
        var keys = new List<(Syntax, bool, BlankPlace)>();
        for (var i = 0; OrderBy != null && i < OrderBy.Arguments.Length; i++)
        {
            var key = OrderBy.Arguments[i] ?? throw Binder.Wrong("ORDERBY needs a formula to sort by.", OrderBy);
            var (descending, blanks) = (false, Blanks);
            if (i + 1 < OrderBy.Arguments.Length && (OrderBy.Arguments[i + 1] == null || Way(b, OrderBy.Arguments[i + 1]!, ref descending, ref blanks)))
                i++;
            keys.Add((key, descending, blanks));
        }
        return keys;
    }

    /// <summary>ASC, DESC, 1, 0, TRUE, FALSE, and after the words BLANKS DEFAULT, BLANKS FIRST or BLANKS LAST.</summary>
    static bool Way(Binder b, Syntax syntax, ref bool descending, ref BlankPlace blanks)
    {
        if (syntax is ConstantSyntax { Value: { IsBlank: false } value } && value.Type is ModelType.WholeNumber or ModelType.DecimalNumber or ModelType.TrueFalse)
        {
            descending = value.Number == 0;
            return true;
        }
        if (syntax is CallSyntax { Arguments.Length: 0, Name: var name } && (name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
        {
            descending = name.Length == 5;
            return true;
        }
        if (b.Word(syntax)?.Split(' ') is not [("ASC" or "DESC") and var way, .. var more])
            return false;
        descending = way == "DESC";
        if (more.Length > 0)
            blanks = more is ["BLANKS", var place] && Blank(place) is { } own ? own : throw Binder.Wrong("Behind ASC or DESC stands BLANKS DEFAULT, BLANKS FIRST or BLANKS LAST.", syntax);
        return true;
    }
}

sealed partial class Binder
{
    /// <summary>The table whose column the formula calculates; null for measures and queries.</summary>
    public TableStore? Calculated;

    /// <summary>Makes ready the table of a window function with its order, and by what the row at hand is found in it.</summary>
    public Arrangement Arrange(WindowCall call, WindowKind kind)
    {
        if (Visual != null && call.Table == null)
            return Along(call, kind);
        if ((call.Axes ?? call.Reset) is { } word)
            throw Wrong($"{call.Call.Name} goes along the axes of the visual or through a table, not both.", word);
        var name = call.Call.Name;
        var sorted = call.Keys(this);
        var parts = call.PartitionBy?.Arguments ?? [];
        TableNode table;
        if (call.Table != null)
            table = Table(call.Table);
        else
        {
            // Without a table it is made of the columns named, as they are chosen outside.
            if (sorted.Count == 0)
                throw Wrong($"{name} needs a table, or ORDERBY with columns of one.", call.Call);
            var columns = new List<ColumnStore>();
            foreach (var syntax in sorted.Select(s => (Syntax?)s.Key).Concat(parts))
            {
                if (syntax is not NameSyntax { Table: not null, Column: not null })
                    throw Wrong($"Where {name} has no table, ORDERBY and PARTITIONBY name columns with the table they are of.", syntax ?? call.Call);
                var column = Column(syntax, name);
                if (columns.Count > 0 && !ReferenceEquals(column.Table, columns[0].Table))
                    throw Wrong($"Where {name} has no table, ORDERBY and PARTITIONBY name columns of one table.", syntax);
                if (!columns.Contains(column))
                    columns.Add(column);
            }
            table = new AllSelectedNode(new Schema([.. columns.Select(c => ColumnInfo.Of(c))]), null, [.. columns], Transition());
        }
        var schema = table.Schema;
        if (sorted.Count == 0 && table is ModelTableNode { Table: var own } && ReferenceEquals(own, Calculated))
            throw Wrong($"In a column of the table itself {name} needs ORDERBY: by itself it would sort by the column that is calculated too.", call.Call);

        var partition = Array.ConvertAll(parts, p => Of(p, "PARTITIONBY"));
        var matched = Array.ConvertAll(call.MatchBy?.Arguments ?? [], m => Of(m, "MATCHBY"));
        var outside = Transition();
        var keys = Keys(table, sorted, out var place, out var isDirect);
        if (keys.Count == 0)
        {
            for (var i = 0; i < schema.Columns.Length; i++)
            {
                if (!Array.Exists(partition, p => p.Column == i))
                    keys.Add(new OrderKey(i, null, false, call.Blanks));
            }
        }
        if (kind != WindowKind.Rank)
        {
            // MATCHBY tells the rows apart, so it also says in which order those stand that are the same in the keys.
            foreach (var match in matched)
            {
                if (match.Column >= 0 && !keys.Exists(k => k.Column == match.Column))
                    keys.Add(new OrderKey(match.Column, null, false, call.Blanks));
            }
        }
        var matches = kind == WindowKind.Part || matched.Length > 0 ? [.. matched.Concat(partition).Distinct().Select(m => Match(m, true)!)] : Matches();
        return new Arrangement(table, place, partition, [.. keys], [.. matches.Where(m => m.Place >= 0), .. matches.Where(m => m.Place < 0).GroupBy(m => m.Whole ?? m.Source!.Table).SelectMany(g => g)],
            kind == WindowKind.Rank ? Arrangement.Uniqueness.None : matched.Length > 0 ? Arrangement.Uniqueness.Sought : Arrangement.Uniqueness.Needed, outside, isDirect);

        // A column of the table, or with RELATED or without one its rows belong to.
        (int Column, ColumnStore? Source, int Part) Of(Syntax? syntax, string function)
        {
            if (syntax is CallSyntax { Name: var related, Arguments: [{ } inner] } && related.Equals("RELATED", StringComparison.OrdinalIgnoreCase))
                syntax = inner;
            var found = Summary.Find(this, schema, syntax ?? throw Wrong($"{function} needs the name of a column.", call.Call), function);
            return (found.Column, found.Source, found.Column >= 0 ? schema.Columns[found.Column].Part : found.Part);
        }

        // All columns that come from the model; for a rank also those of the keys that a row at hand has by their name.
        List<RowMatch> Matches()
        {
            var all = new List<RowMatch>();
            var whole = new HashSet<int>();
            for (var part = 0; part < schema.Parts.Length; part++)
            {
                var store = schema.Parts[part];
                var (rows, at) = WholeAtHand(store, call.Call);
                if (rows < 0 && store.Columns.Any(c => AtHand(c, call.Call).Place >= 0))
                    continue;
                whole.Add(part);
                all.Add(new RowMatch(-1, null, store, part, rows, at));
            }
            for (var i = 0; i < schema.Columns.Length; i++)
            {
                var column = schema.Columns[i];
                if (column.Source != null ? !whole.Contains(column.Part) : kind is WindowKind.Rank or WindowKind.Number && keys.Exists(k => k.Column == i))
                {
                    if (Match((i, column.Source, column.Part), false) is { } match && !all.Exists(m => m.Source != null && ReferenceEquals(m.Source, match.Source)))
                        all.Add(match);
                }
            }
            return all.Count > 0 ? all : throw Wrong($"{name} finds no row of a table all whose columns are added by functions.", call.Call);
        }

        RowMatch? Match((int Column, ColumnStore? Source, int Part) column, bool isNeeded)
        {
            if (column.Source is { } source)
            {
                var (rows, at) = AtHand(source, call.Call);
                return new RowMatch(column.Column, source, null, column.Part, rows, at);
            }
            // A column that a function has added is known by its name alone.
            var info = schema.Columns[column.Column];
            foreach (var scope in Scopes)
            {
                if (scope is { Hidden: false, Open: null } && scope.Schema.Columns.Length > 0 && scope.Find(info.Table, info.Name) is >= 0 and var at)
                    return new RowMatch(column.Column, null, null, -1, scope.Place, at);
            }
            return isNeeded ? throw Wrong($"No row at hand has the column {info.FullName}, by which {name} looks for it.", call.Call) : null;
        }
    }

    /// <summary>The keys a table is sorted by, made ready for its rows.</summary>
    /// <param name="isDirect">Whether they read rows further out themselves.</param>
    List<OrderKey> Keys(TableNode table, List<(Syntax Key, bool Descending, BlankPlace Blanks)> sorted, out int place, out bool isDirect)
    {
        var before = direct;
        direct = 0;
        var keys = Over(table, out place, () => sorted.ConvertAll(s => Scalar(s.Key) is var value && value is ColumnNode column && column.Place == Innermost
            ? new OrderKey(column.Column, null, s.Descending, s.Blanks) : new OrderKey(-1, value, s.Descending, s.Blanks)));
        // A place beyond those with a bit of their own cannot be told from others.
        isDirect = place >= 63 || (direct & ~Node.Bit(place)) != 0;
        direct |= before;
        return keys;
    }

    /// <summary>The rows at hand that have a column of the model; below zero where none do.</summary>
    (int Place, int Column) AtHand(ColumnStore column, CallSyntax call) => Only(s => s.Schema.Find(column), column.ToString()!, call);

    /// <summary>The rows at hand that are whole rows of a table; below zero where none are.</summary>
    (int Place, int Part) WholeAtHand(TableStore table, CallSyntax call) => Only(s => Array.IndexOf(s.Schema.Parts, table), table.Name, call);

    (int Place, int At) Only(Func<RowScope, int> find, string what, CallSyntax call)
    {
        var found = (Place: -1, At: -1);
        foreach (var scope in scopes)
        {
            if (scope.Hidden || scope.Open != null || find(scope) is not (>= 0 and var at))
                continue;
            if (found.Place >= 0)
                throw Wrong($"{call.Name} finds {what} in more than one of the rows at hand.", call);
            found = (scope.Place, at);
            whole = true;
        }
        return found;
    }

    /// <summary>The places of rows whose columns the formula reads itself, as bits, since somebody began to ask.</summary>
    ulong direct;
}
