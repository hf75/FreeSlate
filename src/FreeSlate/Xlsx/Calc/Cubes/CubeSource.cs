using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;

namespace FreeSlate.Xlsx.Calc.Cubes;

/// <summary>
/// A cube the formulas of a workbook ask, with its answers. The questions are the queries in MDX that Excel sends (read out of a trace of its
/// session): so a text that is no member on its own but makes one between braces is taken as Excel takes it.
/// </summary>
/// <param name="connection">What the workbook calls the connection.</param>
/// <param name="cube">The name of the cube in brackets, as queries have it after FROM.</param>
/// <param name="at">Where a cube outside the workbook is; null for the workbook's own data model.</param>
/// <param name="ask">Runs a query; null where the answer is not there yet.</param>
sealed class CubeSource(string connection, string cube, CubeConnection? at, Func<string, MdxResult?> ask)
{
    /// <summary>How many values one query asks for.</summary>
    const int Most = 5000;

    public readonly string Connection = connection;

    public readonly CubeConnection? At = at;

    /// <summary>Whether it is the workbook's own data model.</summary>
    public bool IsModel => At == null;

    /// <summary>Why the engine cannot ask it at all; null where it can.</summary>
    public string? Unable { get; init; }

    /// <summary>What cells show for a member; for others than those of the workbook's model it is their caption.</summary>
    public Func<MdxMember, string> Caption { get; init; } = member => member.Caption;

    /// <summary>Whether an answer is still to come.</summary>
    public bool Pending { get; private set; }

    readonly Dictionary<string, CubeTuple> members = new(StringComparer.Ordinal);
    readonly Dictionary<(string Text, int Order, string By), CubeSet> sets = [];
    readonly Dictionary<string, CubeCount> counts = new(StringComparer.Ordinal);
    readonly Dictionary<string, CubeCell> cells = new(StringComparer.Ordinal);
    readonly List<CubeCell> waiting = [];

    MdxResult? Run(string query, CubeAnswer answer)
    {
        try
        {
            if (ask(query) is { } result)
                return result;
            (answer.Error, Pending) = (CellError.GettingData, true);
        }
        catch (MdxException e) when (!e.IsLimit)
        {
            answer.Error = CellError.NotAvailable;
        }
        catch (Exception e) when (IsModel && e is MdxException or DaxException or InvalidDataException)
        {
            answer.Unable = e.Message;
        }
        catch (Exception e) when (!IsModel && e is not (OutOfMemoryException or OperationCanceledException))
        {
            // What Excel's documentation says of a server that does not answer.
            answer.Error = CellError.Name;
        }
        return null;
    }

    // ------------------------------------------------------------------------------------------------- members

    /// <summary>
    /// The member or the tuple a text means: exactly one ("[Color].[Red]", "Red", "{([Products].[Color].&amp;[Red],[Dates].[Year].&amp;[2023])}"). A level or a
    /// set of several are none, and neither is a tuple whose value is a fault; a measure by itself is one even if it always fails (measured).
    /// </summary>
    public CubeTuple Member(string text)
    {
        if (members.TryGetValue(text, out var known))
            return known;
        var answer = new CubeTuple();
        if (Run($"SELECT {{{text}}} ON 0 FROM {cube} CELL PROPERTIES CELL_ORDINAL", answer) is { } result)
        {
            if (result.Axes is [{ Tuples: [var only] }])
                answer = Told(only, only.Count == 1 ? default : result.Cells[0]);
            else
                answer.Error = CellError.NotAvailable;
        }
        return members[text] = answer;
    }

    /// <summary>The tuple of members that are known each by itself; none where no row has all of them. Whether there is a value does not matter (measured).</summary>
    public CubeTuple Together(string[] names)
    {
        var text = $"({string.Join(',', names)})";
        var key = "=" + text;
        if (names.Length < 2 || members.TryGetValue(text, out var known) && known.IsKnown)
            return Member(names.Length == 1 ? names[0] : text);
        if (members.TryGetValue(key, out known))
            return known;
        var answer = new CubeTuple();
        if (Run($"SELECT {{{text}}} ON 0 FROM {cube} CELL PROPERTIES CELL_ORDINAL", answer) is { } result)
        {
            if (result.Axes is [{ Tuples: [var only] }])
                answer = Told(only, default);
            else
                answer.Error = CellError.NotAvailable;
        }
        return members[key] = answer;
    }

    /// <summary>What a tuple of a query stands for, and each of its members.</summary>
    CubeTuple Told(IReadOnlyList<MdxMember> tuple, in MdxCell cell)
    {
        if (cell.Error != null || tuple.Count == 0)
            return new CubeTuple { Error = CellError.NotAvailable };
        foreach (var member in tuple)
        {
            if (tuple.Count > 1)
                members.TryAdd(member.UniqueName, new CubeTuple { Names = [member.UniqueName], Hierarchies = [member.Hierarchy], Caption = Caption(member) });
        }
        var told = new CubeTuple { Names = [.. tuple.Select(m => m.UniqueName)], Hierarchies = [.. tuple.Select(m => m.Hierarchy)], Caption = Caption(tuple[^1]) };
        if (tuple.Count == 1)
            members.TryAdd(told.Names[0], told);
        return told;
    }

    /// <summary>A member or a tuple by its unique names.</summary>
    public CubeTuple Tuple(string[] names)
    {
        if (names.Length == 1)
            return Member(names[0]);
        var parts = Array.ConvertAll(names, Member);
        if (Array.Find(parts, p => !p.IsKnown) is { } none)
            return none;
        return new CubeTuple { Names = names, Hierarchies = [.. parts.SelectMany(p => p.Hierarchies)], Caption = parts.Length == 0 ? "" : parts[^1].Caption };
    }

    /// <summary>What a key figure has: 1 its value, 2 its goal, 3 the state, 4 the trend, 5 the weight, 6 the member of time it is for.</summary>
    public CubeTuple Figure(string name, int property)
    {
        string[] functions = ["KPIValue", "KPIGoal", "KPIStatus", "KPITrend", "KPIWeight", "KPICurrentTimeMember"];
        return Member($"{functions[property - 1]}(\"{name.Replace("\"", "\"\"", StringComparison.Ordinal)}\")");
    }

    /// <summary>A property of a member, as cubes of a server have them; the workbook's own model has none for cells (measured).</summary>
    public CubeCell Property(string member, string name)
    {
        var key = $"{member}\n.{name}";
        if (cells.TryGetValue(key, out var known))
            return known;
        var answer = new CubeCell([member], "", []) { Waits = false };
        if (Run($"WITH MEMBER [Measures].[XL_SP] AS '{Quoted(member)}.Properties(\"{Quoted(name.Replace("\"", "\"\"", StringComparison.Ordinal))}\")' SELECT {{[Measures].[XL_SP]}} ON 0 FROM {cube} CELL PROPERTIES VALUE", answer) is { } result)
            Tell(answer, result.Cells[0]);
        return cells[key] = answer;
    }

    // ------------------------------------------------------------------------------------------------- sets

    /// <summary>A set by its text, sorted as CUBESET sorts it.</summary>
    /// <param name="by">The unique names of the member or tuple by whose values it is sorted (1 and 2).</param>
    public CubeSet Set(string text, int order = 0, string[]? by = null)
    {
        by ??= [];
        var key = (text, order, string.Join('\n', by));
        if (sets.TryGetValue(key, out var known))
            return known;
        var set = new CubeSet(text, order, by);
        // That it is sorted does not matter to whether it is one, and its hierarchies are to be known before it can be sorted by names.
        if (order != 0 && Set(text) is var plain)
        {
            (set.Error, set.Unable, set.Hierarchies) = (plain.Error, plain.Unable, plain.Hierarchies);
            if (plain.IsWhole && plain.First.Length == 0)
                set.IsWhole = true;
        }
        else
            Fill(set, 1, set);
        return sets[key] = set;
    }

    /// <summary>One of a set's tuples, counted from 1; null where it has not so many.</summary>
    public CubeTuple? Ranked(CubeSet set, int rank)
    {
        var fault = new CubeTuple { Error = set.Error, Unable = set.Unable };
        if (fault.IsKnown && rank > set.First.Length && !set.IsWhole)
            Fill(set, Math.Max(rank, Math.Max(32, 2 * set.First.Length)), fault);
        return !fault.IsKnown ? fault : rank <= set.First.Length ? set.First[rank - 1] : null;
    }

    /// <summary>Asks for the first tuples of a set.</summary>
    /// <param name="answer">Where a fault goes: one of tuples farther back is none of the set.</param>
    void Fill(CubeSet set, int count, CubeAnswer answer)
    {
        var sorted = set.Order switch
        {
            1 or 2 => $"ORDER({set.Text},({string.Join(',', set.By)}),{(set.Order == 1 ? "BASC" : "BDESC")})",
            // By the caption of the last member, as cells show it: of pairs of a color and a year all of 2024 come together (measured).
            3 or 4 when set.Hierarchies.Length > 0 => $"ORDER({set.Text},{set.Hierarchies[^1]}.CurrentMember.Properties(\"MEMBER_CAPTION\"),{(set.Order == 3 ? "BASC" : "BDESC")})",
            5 or 6 => $"HIERARCHIZE({set.Text})",
            _ => set.Text,
        };
        // The order of the cube backwards: there is no function for that.
        var backwards = set.Order == 6;
        if (Run($"SELECT {{{(backwards ? sorted : $"HEAD({sorted},{count.ToString(CultureInfo.InvariantCulture)})")}}} ON 0 FROM {cube} CELL PROPERTIES CELL_ORDINAL", answer) is not { } result)
            return;
        if (result.Axes is not [var axis])
        {
            answer.Error = CellError.NotAvailable;
            return;
        }
        // Behind a measure that fails nothing of the set is there for CUBERANKEDMEMBER (measured: {[Total],[Wrong],[Orders]} has its first member only).
        var first = new CubeTuple[axis.Tuples.Count];
        for (var i = 0; i < first.Length; i++)
            first[i] = i > 0 && !first[i - 1].IsKnown ? first[i - 1] : Told(axis.Tuples[i], result.Cells[i]);
        if (backwards)
            Array.Reverse(first);
        if (set.Order == 0)
            set.Hierarchies = [.. axis.Hierarchies];
        (set.First, set.IsWhole) = (first, backwards || first.Length < count);
        // A set whose first measure fails is none, while the others' faults are their own (measured).
        if (count == 1 && first is [{ IsKnown: false } none])
            (answer.Error, answer.Unable) = (none.Error, none.Unable);
    }

    /// <summary>How many tuples a set has.</summary>
    public CubeCount Count(string set)
    {
        if (counts.TryGetValue(set, out var known))
            return known;
        var answer = new CubeCount();
        if (Run($"WITH MEMBER [Measures].[XL_SD] AS 'COUNT({Quoted(set)})' SELECT {{[Measures].[XL_SD]}} ON 0 FROM {cube} CELL PROPERTIES VALUE", answer) is { } result)
        {
            if (result.Cells is [{ Error: null } cell])
                answer.Number = cell.Value.Number;
            else
                answer.Error = CellError.NotAvailable;
        }
        return counts[set] = answer;
    }

    // ------------------------------------------------------------------------------------------------- values

    /// <summary>The value where some members and sets meet. It is not known yet the first time it is asked for: <see cref="Ask"/> asks for all together.</summary>
    /// <param name="hierarchies">The hierarchies of the members, one for each.</param>
    public CubeCell Cell(string[] names, string[] hierarchies, CubeSet[] sets)
    {
        // However the arguments stand, it is the same place.
        Array.Sort(hierarchies, names, StringComparer.Ordinal);
        var group = new StringBuilder();
        foreach (var hierarchy in hierarchies)
            group.Append(hierarchy).Append('\n');
        foreach (var set in sets)
            group.Append('\n').Append(set.Text);
        var key = $"{string.Join('\n', names)}\n{group}";
        if (cells.TryGetValue(key, out var known))
            return known;
        var cell = new CubeCell(names, group.ToString(), sets);
        cells[key] = cell;
        waiting.Add(cell);
        return cell;
    }

    /// <summary>Asks for all values that wait, those with the same hierarchies in one query.</summary>
    public void Ask()
    {
        if (waiting.Count == 0)
            return;
        CubeCell[] asked = [.. waiting];
        waiting.Clear();
        foreach (var group in asked.GroupBy(c => c.Group, StringComparer.Ordinal))
        {
            foreach (var some in group.Chunk(Most))
                Ask(some);
        }
    }

    void Ask(CubeCell[] some)
    {
        var first = some[0];
        // Without a member there is no axis and no value, whatever the sets are (measured: CUBEVALUE("ThisWorkbookDataModel") shows nothing).
        if (first.Names.Length == 0)
        {
            foreach (var cell in some)
                cell.Waits = false;
            return;
        }
        var query = new StringBuilder();
        // A set is a member calculated for it, and stands where the others are looked at.
        for (var i = 0; i < first.Sets.Length; i++)
            query.Append(i == 0 ? "WITH " : "").Append("MEMBER ").Append(first.Sets[i].Hierarchies[0]).Append(".[XL_SD").Append(i).Append("] AS 'AGGREGATE(").Append(Quoted(first.Sets[i].Text)).Append(")' ");
        query.Append("SELECT {");
        for (var i = 0; i < some.Length; i++)
            query.Append(i == 0 ? "(" : ",(").AppendJoin(',', some[i].Names).Append(')');
        query.Append("} ON 0 FROM ").Append(cube);
        for (var i = 0; i < first.Sets.Length; i++)
            query.Append(i == 0 ? " WHERE(" : ",").Append(first.Sets[i].Hierarchies[0]).Append(".[XL_SD").Append(i).Append(']');
        query.Append(first.Sets.Length > 0 ? ")" : "").Append(" CELL PROPERTIES VALUE, FORMAT_STRING");
        var fault = new CubeCount();
        if (Run(query.ToString(), fault) is not { } result)
        {
            // One that cannot be asked for spoils the query for all of them.
            if (some.Length > 1 && fault.Error == CellError.NotAvailable)
            {
                Ask(some[..(some.Length / 2)]);
                Ask(some[(some.Length / 2)..]);
                return;
            }
            foreach (var cell in some)
                (cell.Waits, cell.Error, cell.Unable) = (false, fault.Error, fault.Unable);
            return;
        }
        // Members no row has together are not on the axis: there is nothing.
        var found = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < result.Axes[0].Tuples.Count; i++)
            found[string.Join('\n', result.Axes[0].Tuples[i].Select(m => m.UniqueName))] = i;
        foreach (var cell in some)
        {
            cell.Waits = false;
            if (found.TryGetValue(string.Join('\n', cell.Names), out var place))
                Tell(cell, result.Cells[place]);
        }
    }

    static void Tell(CubeCell cell, in MdxCell answer)
    {
        if (answer.Error != null)
            cell.Error = CellError.NotAvailable;
        else
            (cell.Value, cell.Format) = (answer.Value, answer.Format);
    }

    /// <summary>Forgets what the cube had no answer to yet, so that it is asked again.</summary>
    public void Retry()
    {
        if (!Pending)
            return;
        Pending = false;
        Leave(members);
        Leave(sets);
        Leave(counts);
        Leave(cells);

        static void Leave<TKey, TAnswer>(Dictionary<TKey, TAnswer> answers) where TKey : notnull where TAnswer : CubeAnswer
        {
            foreach (var (key, answer) in answers)
            {
                if (answer.Error == CellError.GettingData)
                    answers.Remove(key);
            }
        }
    }

    /// <summary>A text as it stands between single quotes.</summary>
    static string Quoted(string text) => text.Replace("'", "''", StringComparison.Ordinal);
}
