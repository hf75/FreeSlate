using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// Calculations of visuals. The engine in Excel does not know them, so that nobody here can be asked what they give; they are held against their
/// documentation: for visuals put together by chance the same is reckoned here cell by cell.
/// </summary>
public sealed class DaxVisuals : SmallSteps
{
    public override string Name => "dax, visual calculations";

    /// <summary>How many visuals are put together.</summary>
    const int Visuals = 20;

    /// <summary>An axis with its levels from the outermost on.</summary>
    /// <param name="Levels">The columns each level adds.</param>
    /// <param name="Totals">For each level the column that says which cells are totals of it.</param>
    /// <param name="Order">The columns its ORDER BY names.</param>
    sealed record Axis(string Name, string[][] Levels, string?[] Totals, (string Column, bool Descending)[] Order);

    /// <summary>A formula, and what it gives for each cell.</summary>
    sealed record Reckoned(string Formula, Func<Sheet, double?[]> Wanted);

    public override void Run(string folder)
    {
        var model = DaxBook.Read("star").Build();
        for (var seed = 1; seed <= Visuals; seed++)
            Chance(model, new Random(seed), $"visual {seed}");
        Written(model);
    }

    // ---- By chance

    static readonly string[][] Families =
    [
        ["Dates[Year]", "Dates[Quarter]", "Dates[MonthNo]"],
        ["Categories[Category]", "Products[Color]", "Products[Product]"],
        ["Regions[Country]", "Customers[Region]", "Customers[Name]"],
    ];

    void Chance(DataModel model, Random random, string what)
    {
        var families = Families.OrderBy(_ => random.Next()).ToArray();
        string[] names = random.Next(6) == 0 ? ["ROWS", "COLUMNS", "ROWPAGES"] : random.Next(3) == 0 ? ["ROWS"] : random.Next(4) == 0 ? ["COLUMNS", "ROWS"] : ["ROWS", "COLUMNS"];
        var (axes, groups) = (new List<Axis>(), new List<string>());
        foreach (var name in names)
        {
            var columns = families[axes.Count].Where(_ => random.Next(3) > 0).DefaultIfEmpty(families[axes.Count][0]).ToArray();
            // Now and then two columns are one level.
            var levels = columns.Length > 1 && random.Next(4) == 0 ? columns.Skip(2).Select(c => new[] { c }).Prepend(columns[..2]).ToArray() : columns.Select(c => new[] { c }).ToArray();
            var hasTotals = random.Next(4) > 0;
            groups.Add(!hasTotals ? string.Join(", ", columns)
                : $"ROLLUPADDISSUBTOTAL({string.Join(", ", levels.Select((l, i) => $"{(l.Length > 1 ? $"ROLLUPGROUP({string.Join(", ", l)})" : l[0])}, \"{name}{i}\""))})");
            var own = columns.Select(Bare).ToArray();
            var order = own.Where(_ => random.Next(2) == 0).Select(c => (c, random.Next(3) == 0)).ToArray();
            if (random.Next(6) == 0)
                order = [("Value", random.Next(2) == 0), .. order];
            axes.Add(new Axis(name, Array.ConvertAll(levels, l => Array.ConvertAll(l, Bare)), [.. levels.Select((_, i) => hasTotals ? name + i : null)], order));
        }
        var shape = string.Join(" ", axes.Select(a => $"AXIS {a.Name} "
            + string.Join(" ", a.Levels.Select((l, i) => $"GROUP {string.Join(", ", l.Select(c => $"[{c}]"))}{(a.Totals[i] is { } total ? $" TOTAL [{total}]" : "")}"))
            + (a.Order.Length == 0 ? "" : $" ORDER BY {string.Join(", ", a.Order.Select(o => $"[{o.Column}]{(o.Descending ? " DESC" : "")}"))}")));
        var table = $"DEFINE TABLE v = SUMMARIZECOLUMNS({string.Join(", ", groups)}, \"Value\", [Pieces sold]) WITH VISUAL SHAPE {shape}{(random.Next(3) == 0 ? " DENSIFY \"Added\"" : "")}";
        // In what order the rows come says nothing.
        var evaluate = " EVALUATE v ORDER BY " + string.Join(", ", axes.SelectMany(a => a.Levels.SelectMany(l => l).Concat(a.Totals.OfType<string>())).Select(c => $"v[{c}]"));
        var sheet = new Sheet(model.Evaluate(table + evaluate), [.. axes]);
        var reckoned = Enumerable.Range(0, 12).Select(_ => Formula(random, sheet)).ToArray();
        var query = table + string.Concat(reckoned.Select((r, i) => $" COLUMN v[x{i}] = {r.Formula}")) + evaluate;
        var wanted = Array.ConvertAll(reckoned, r => r.Wanted(sheet));
        foreach (var (way, options) in new[] { ("", new DaxOptions()), (", one by one", new DaxOptions { OneByOne = true }), (", few at a time", new DaxOptions { MostCells = 4 }) })
        {
            // One by one the cells are put in order anew for each of them.
            if (options.OneByOne && sheet.Count > 50)
                continue;
            DaxTable got;
            try
            {
                got = model.Evaluate(query, null, options);
            }
            catch (DaxException e)
            {
                Is($"{what}{way}: {query}", "a table", $"{e.Error}: {e.Message}");
                continue;
            }
            Is($"{what}{way}: cells", sheet.Count, got.Rows);
            for (var i = 0; i < reckoned.Length && got.Rows == sheet.Count; i++)
            {
                var column = got.Columns.Count - reckoned.Length + i;
                var cell = Array.FindIndex(wanted[i], v => true);
                for (cell = 0; cell < got.Rows; cell++)
                {
                    var (one, other) = (wanted[i][cell], got[cell, column].IsBlank ? (double?)null : got[cell, column].Number);
                    if (one.HasValue != other.HasValue || one is { } a && other is { } b && Math.Abs(a - b) > 1e-9 * Math.Max(1, Math.Abs(a)))
                        break;
                }
                Is($"{what}{way}: {reckoned[i].Formula} in {shape}{(cell < got.Rows ? $", cell {cell}: {sheet.Said(cell)}" : "")}",
                    cell < got.Rows ? $"{wanted[i][cell]}" : "", cell < got.Rows ? $"{(got[cell, column].IsBlank ? "" : got[cell, column].Number)} " : "");
            }
        }
    }

    static string Bare(string column) => column[(column.IndexOf('[') + 1)..^1];

    static Reckoned Formula(Random random, Sheet sheet)
    {
        var axes = sheet.Axes;
        // The axes gone along: the one named last is the outermost.
        var named = axes.OrderBy(_ => random.Next()).Take(random.Next(1, axes.Length + 1)).ToArray();
        var words = random.Next(4) == 0 ? "" : string.Join(" ", named.Select(a => a.Name));
        Axis[] along = words == "" ? [axes[0]] : [.. named.Reverse()];
        var every = axes.SelectMany(a => a.Levels.SelectMany(l => l)).ToArray();
        var (keys, sorted) = (new List<string>(), new List<(string Column, bool Descending, string Blanks)>());
        var blanks = random.Next(5) switch { 0 => "FIRST", 1 => "LAST", _ => "" };
        for (var i = random.Next(3) == 0 ? random.Next(1, 3) : 0; i > 0; i--)
        {
            var (column, descending, place) = (random.Next(2) == 0 ? "Value" : every[random.Next(every.Length)], random.Next(2) == 0, random.Next(4) switch { 0 => "FIRST", 1 => "LAST", _ => "" });
            if (sorted.Exists(s => s.Column == column))
                continue;
            keys.Add($"[{column}], {(descending ? "DESC" : "ASC")}{(place == "" ? "" : " BLANKS " + place)}");
            sorted.Add((column, descending, place == "" ? blanks : place));
        }
        object? reset = null;
        var reads = "";
        switch (random.Next(7))
        {
            case 0: (reset, reads) = (1, "HIGHESTPARENT"); break;
            case 1: (reset, reads) = (-1, "LOWESTPARENT"); break;
            case 2: reads = "NONE"; break;
            case 3:
                var number = random.Next(-4, 5);
                (reset, reads) = (number == 0 ? null : number, $"{number}");
                break;
            case 4:
                var column = every[random.Next(every.Length)];
                (reset, reads) = (column, $"[{column}]");
                break;
        }
        var by = keys.Count == 0 ? "" : $"ORDERBY({string.Join(", ", keys)})";
        string Rest(params string[] before) => string.Join(", ", before.Concat(new[] { words, by, blanks, reads }.Where(w => w != "")));
        double?[] Walked(Sheet s, Func<List<int>, int, IEnumerable<int>> cells, Func<IEnumerable<double>, double?>? make = null) =>
            [.. s.Walks(along, reset, sorted, blanks).Select(w => (make ?? Sum)(cells(w.Row, w.At).Select(c => s.Value(c)).OfType<double>()))];

        var (one, other, isWith) = (random.Next(-3, 5), random.Next(-3, 5), random.Next(3));
        var size = random.Next(1, 5);
        var said = isWith == 0 ? "" : isWith == 1 ? ", TRUE" : ", FALSE()"[..7];
        switch (random.Next(17))
        {
            case 0:
                return new($"FIRST({Rest("[Value]")})", s => Walked(s, (row, _) => [row[0]]));
            case 1:
                return new($"LAST({Rest("[Value]")})", s => Walked(s, (row, _) => [row[^1]]));
            case 2:
                // A number behind the column says how many steps, and not where it starts anew.
                return new($"PREVIOUS({(reads != "" && (reads[0] == '-' || char.IsAsciiDigit(reads[0])) ? Rest("[Value]", "1") : Rest("[Value]"))})", s => Walked(s, (row, at) => Some(row, at - 1, at - 1)));
            case 3:
                return new($"NEXT({Rest("[Value]", $"{size}")})", s => Walked(s, (row, at) => Some(row, at + size, at + size)));
            case 4:
                return new($"RUNNINGSUM({Rest("[Value]")})", s => Walked(s, (row, at) => Some(row, 0, at)));
            case 5:
                return new($"MOVINGAVERAGE({Rest("[Value]", $"{size}{said}")})", s => Walked(s, (row, at) => isWith == 2 ? Some(row, at - size, at - 1) : Some(row, at - size + 1, at), v => v.Any() ? v.Average() : null));
            case 6:
                one = one == 0 ? 1 : one;
                return new($"SUMX(RANGE({Rest($"{one}{said}")}), [Value])",
                    s => Walked(s, (row, at) => one < 0 ? Some(row, at + one, isWith == 2 ? at - 1 : at) : Some(row, isWith == 2 ? at + 1 : at, at + one)));
            case 7 or 8:
                {
                    var (isUp, isAll, axis) = (random.Next(2) == 0, random.Next(3) == 0, words == "" ? axes[0].Name : words);
                    var name = (isUp ? "COLLAPSE" : "EXPAND") + (isAll ? "ALL" : "");
                    return new($"{name}(SUM([Value]), {axis}{(isAll || random.Next(2) == 0 && (size = 1) == 1 ? "" : $", {size}")})", s => s.Moved(along, isUp, isAll ? 99 : size, c => c));
                }
            case 9:
                {
                    var (isUp, columns) = (random.Next(2) == 0, every.OrderBy(_ => random.Next()).Take(random.Next(1, 3)).ToArray());
                    return new($"{(isUp ? "COLLAPSE" : "EXPAND")}(SUM([Value]), {string.Join(", ", columns.Select(c => $"[{c}]"))})", s => s.Moved(columns, isUp));
                }
            case 10 or 11:
                {
                    var (isWithTotals, columns, cell) = (random.Next(2) == 0, every.OrderBy(_ => random.Next()).Take(random.Next(1, 3)).ToArray(), random.Next(sheet.Count));
                    var given = columns.Select(c => $", [{c}], {(sheet[cell, c].IsBlank ? "BLANK()" : sheet[cell, c].Type == ModelType.Text ? $"\"{sheet[cell, c].Text}\"" : sheet[cell, c].ToString())}");
                    return new($"{(isWithTotals ? "LOOKUPWITHTOTALS" : "LOOKUP")}(SUM([Value]){string.Concat(given)})", s => s.LookedUp([.. columns.Select(c => (c, s[cell, c]))], isWithTotals));
                }
            case 12:
                {
                    var column = every[random.Next(every.Length)];
                    return new($"IF(ISATLEVEL([{column}]), 1, 0)", s => [.. Enumerable.Range(0, s.Count).Select(c => (double?)(s.Has(c, column) ? 1 : 0))]);
                }
            case 13:
                return new($"CALCULATE(SUM([Value]), OFFSET({Rest($"{one}")}))", s => Walked(s, (row, at) => Some(row, at + one, at + one)));
            case 14:
                return new($"SUMX(INDEX({Rest($"{one}")}), [Value])", s => Walked(s, (row, _) => one == 0 ? [] : one > 0 ? Some(row, one - 1, one - 1) : Some(row, row.Count + one, row.Count + one)));
            case 15:
                {
                    var (fromRow, toRow) = (random.Next(2) == 0, random.Next(2) == 0);
                    int Edge(int number, bool isRow, int at, int count) => isRow ? at + number : number < 0 ? count + number : Math.Max(number, 1) - 1;
                    return new($"SUMX(WINDOW({Rest($"{one}, {(fromRow ? "REL" : "ABS")}, {other}, {(toRow ? "REL" : "ABS")}")}), [Value])",
                        s => Walked(s, (row, at) => Some(row, Edge(one, fromRow, at, row.Count), Edge(other, toRow, at, row.Count))));
                }
            default:
                {
                    var kind = random.Next(3);
                    return new(kind == 0 ? $"ROWNUMBER({Rest()})" : $"RANK({Rest(kind == 1 ? "DENSE" : "SKIP")})", s =>
                        [.. s.Walks(along, reset, sorted, blanks).Select(w =>
                        {
                            if (kind == 0 || sorted.Count == 0)
                                return (double?)w.At + 1;
                            var before = w.Row.Where(c => s.Compare(c, w.Row[w.At], sorted) < 0).ToList();
                            return 1 + (kind == 2 ? before.Count : before.Where((c, i) => i == 0 || s.Compare(before[i - 1], c, sorted) != 0).Count());
                        })]);
                }
        }

        static double? Sum(IEnumerable<double> values) => values.Any() ? values.Sum() : null;
        static IEnumerable<int> Some(List<int> row, int from, int to) => row.Where((_, i) => i >= from && i <= to);
    }

    /// <summary>The cells of a visual, and how one goes from one to others.</summary>
    sealed class Sheet
    {
        readonly DaxTable rows;
        readonly Dictionary<string, int> places;
        readonly int[][] depths;

        public readonly Axis[] Axes;

        public Sheet(DaxTable rows, Axis[] axes)
        {
            (this.rows, Axes) = (rows, axes);
            places = rows.Columns.Select((c, i) => (Name: Bare(c.Name), i)).ToDictionary(c => c.Name, c => c.i);
            // A cell has the levels above the first it is a total of.
            depths = [.. Enumerable.Range(0, rows.Rows).Select(cell => Array.ConvertAll(axes, a => a.Totals.TakeWhile(t => t == null || !this[cell, t].Logical).Count()))];
        }

        public int Count => rows.Rows;

        public ModelValue this[int cell, string column] => rows[cell, places[column]];

        public double? Value(int cell) => this[cell, "Value"].IsBlank ? null : this[cell, "Value"].Number;

        public string Said(int cell) => string.Join(", ", Enumerable.Range(0, rows.Columns.Count).Select(c => $"{Bare(rows.Columns[c].Name)} {rows.Text(cell, c)}"));

        (int Axis, int Level) LevelOf(string column)
        {
            var axis = Array.FindIndex(Axes, a => a.Levels.Any(l => l.Contains(column)));
            return (axis, Array.FindIndex(Axes[axis].Levels, l => l.Contains(column)));
        }

        public bool Has(int cell, string column) => LevelOf(column) is var (axis, level) && depths[cell][axis] > level;

        string Written(int cell, string column) => this[cell, column].IsBlank ? "-" : this[cell, column].ToString();

        /// <summary>What tells the place of a cell, as far as some levels of each axis go.</summary>
        string Place(int cell, int[] levels) => string.Join("|", Axes.SelectMany((a, i) => a.Levels.Take(levels[i]).SelectMany(l => l).Select(c => Written(cell, c))));

        /// <summary>The cells one goes along for each cell, and where in these it stands.</summary>
        /// <param name="along">The axes, the outermost first.</param>
        /// <param name="reset">Where it starts anew: a column, or a number of columns from the top, or below zero of levels up from the cell.</param>
        public (List<int> Row, int At)[] Walks(Axis[] along, object? reset, List<(string Column, bool Descending, string Blanks)> sorted, string blanks)
        {
            // Behind ORDERBY each axis has the order of the visual, and then that of its columns.
            List<(string Column, bool Descending, string Blanks)> keys = [.. sorted, .. along.SelectMany(a => a.Order.Select(o => (o.Column, o.Descending, blanks)).Concat(a.Levels.SelectMany(l => l).Select(c => (c, false, blanks))))];
            var walks = new (List<int>, int)[Count];
            foreach (var together in Enumerable.Range(0, Count).GroupBy(Part))
            {
                var row = together.ToList();
                row.Sort((a, b) => Compare(a, b, keys));
                for (var i = 0; i < row.Count; i++)
                    walks[row[i]] = (row, i);
            }
            return walks;

            string Part(int cell)
            {
                var others = Axes.Except(along).SelectMany(a => a.Levels.SelectMany(l => l));
                return string.Join(",", depths[cell]) + "/" + string.Join("|", others.Concat(Parting(cell)).Select(c => Written(cell, c)));
            }

            IEnumerable<string> Parting(int cell)
            {
                var hierarchy = along.SelectMany(a => a.Levels.SelectMany(l => l)).ToList();
                switch (reset)
                {
                    case string column:
                        // The column and all above it; one of another axis parts the cells already.
                        return hierarchy.Contains(column) ? hierarchy.Take(hierarchy.IndexOf(column) + 1) : [];
                    case int number when number > 0:
                        return hierarchy.Take(number);
                    case int number:
                        // As many levels above that of the cell, or more.
                        var levels = along.SelectMany(a => a.Levels).ToList();
                        var own = levels.FindLastIndex(l => Has(cell, l[0]));
                        var up = Math.Min(-number, levels.Count - 1);
                        return up == 0 ? [] : levels.Take(Math.Max(own - up + 1, 0)).SelectMany(l => l);
                    default:
                        return [];
                }
            }
        }

        public int Compare(int a, int b, List<(string Column, bool Descending, string Blanks)> keys)
        {
            foreach (var (column, descending, blanks) in keys)
            {
                var (one, other) = (this[a, column], this[b, column]);
                if (one.IsBlank != other.IsBlank && blanks != "")
                    return one.IsBlank == (blanks == "FIRST") ? -1 : 1;
                var by = one.IsBlank || other.IsBlank ? other.IsBlank.CompareTo(one.IsBlank)
                    : one.Type == ModelType.Text ? string.Compare(one.Text, other.Text, StringComparison.OrdinalIgnoreCase) : one.Number.CompareTo(other.Number);
                if (by != 0)
                    return descending ? -by : by;
            }
            return 0;
        }

        /// <summary>For each cell the sum of those it becomes some levels up or down.</summary>
        public double?[] Moved(Axis[] along, bool isUp, int steps, Func<int, int> _) => Sums(cell =>
        {
            var (moved, left) = ((int[])depths[cell].Clone(), steps);
            // Up the innermost goes first, down the outermost.
            foreach (var axis in (isUp ? along.Reverse() : along).Select(a => Array.IndexOf(Axes, a)))
            {
                for (; left > 0 && (isUp ? moved[axis] > 0 : moved[axis] < Axes[axis].Levels.Length); left--)
                    moved[axis] += isUp ? -1 : 1;
            }
            return moved;
        });

        /// <summary>The same with none of some columns, or with all of them.</summary>
        public double?[] Moved(string[] columns, bool isUp) => Sums(cell =>
        {
            var moved = (int[])depths[cell].Clone();
            foreach (var (axis, level) in columns.Select(LevelOf))
                moved[axis] = isUp ? Math.Min(moved[axis], level) : Math.Max(moved[axis], level + 1);
            return moved;
        });

        double?[] Sums(Func<int, int[]> moved)
        {
            var known = new Dictionary<string, ILookup<string, int>>();
            var sums = new double?[Count];
            for (var cell = 0; cell < Count; cell++)
            {
                var (own, there) = (depths[cell], moved(cell));
                int[] common = [.. own.Zip(there, Math.Min)];
                var key = $"{string.Join(",", there)}/{string.Join(",", common)}";
                if (!known.TryGetValue(key, out var others))
                    known[key] = others = Enumerable.Range(0, Count).Where(c => depths[c].SequenceEqual(there)).ToLookup(c => Place(c, common));
                double[] values = [.. others[Place(cell, common)].Select(Value).OfType<double>()];
                sums[cell] = values.Length == 0 ? null : values.Sum();
            }
            return sums;
        }

        /// <summary>For each cell the one at another place: some columns have other values, and the rest those of the cell or, of totals, none.</summary>
        public double?[] LookedUp((string Column, ModelValue Value)[] given, bool isWithTotals)
        {
            var every = Axes.SelectMany(a => a.Levels.SelectMany(l => l)).ToArray();
            var all = Enumerable.Range(0, Count).ToLookup(cell => string.Join("|", every.Select(c => Has(cell, c) ? Written(cell, c) : "*")));
            return [.. Enumerable.Range(0, Count).Select(cell =>
            {
                var place = string.Join("|", every.Select(c => Array.Find(given, g => g.Column == c) is { Column: not null } own ? own.Value.IsBlank ? "-" : own.Value.ToString() : !isWithTotals && Has(cell, c) ? Written(cell, c) : "*"));
                double[] values = [.. all[place].Select(Value).OfType<double>()];
                return values.Length == 0 ? null : (double?)values.Sum();
            })];
        }
    }

    // ---- By hand

    /// <summary>Four quarters of two years with their totals.</summary>
    const string Years = "TABLE v = SUMMARIZECOLUMNS(ROLLUPADDISSUBTOTAL(Dates[Year], \"yt\", Dates[Quarter], \"qt\"), TREATAS({2022, 2023}, Dates[Year]), \"Value\", [Pieces sold]) "
        + "WITH VISUAL SHAPE AXIS ROWS GROUP [Year] TOTAL [yt] GROUP [Quarter] TOTAL [qt] ORDER BY [Year], [Quarter]";

    void Written(DataModel model)
    {
        // The same said in other words.
        foreach (var (one, other) in new[]
        {
            ("SUM([Value])", "[Value]"), ("v[Value]", "[Value]"), ("SUMX(v, [Value] * 2)", "[Value] * 2"), ("MAX([Year])", "[Year]"), ("SELECTEDVALUE([Quarter])", "[Quarter]"), ("COUNTROWS(v)", "1"),
            ("RUNNINGSUM([Value], 1)", "RUNNINGSUM([Value], [Year])"), ("RUNNINGSUM([Value], HIGHESTPARENT)", "RUNNINGSUM([Value], ROWS, 1)"), ("RUNNINGSUM([Value], -1)", "RUNNINGSUM([Value], LOWESTPARENT)"),
            ("RUNNINGSUM([Value])", "CALCULATE(SUM([Value]), WINDOW(1, ABS, 0, REL, ROWS))"), ("RUNNINGSUM([Value], ROWS, ORDERBY([Value], DESC), LAST, NONE)", "SUMX(WINDOW(1, ABS, 0, REL, ORDERBY([Value], DESC)), [Value])"),
            ("PREVIOUS([Value])", "NEXT([Value], -1)"), ("PREVIOUS([Value], 2)", "CALCULATE([Value], OFFSET(-2, ROWS))"), ("FIRST([Value], -1)", "CALCULATE([Value], INDEX(1, ROWS, , , , , LOWESTPARENT))"),
            ("LAST([Value])", "CALCULATE([Value], INDEX(-1))"), ("MOVINGAVERAGE([Value], 3)", "AVERAGEX(RANGE(-2), [Value])"), ("MOVINGAVERAGE([Value], 3, FALSE)", "AVERAGEX(RANGE(-3, FALSE), [Value])"),
            ("COLLAPSE([Value], [Year])", "COLLAPSEALL([Value], ROWS)"), ("COLLAPSE([Value], [Year], [Quarter])", "COLLAPSEALL([Value], ROWS)"), ("COLLAPSE([Value], ROWS, 0)", "[Value]"),
            ("CALCULATE([Value], COLLAPSE(ROWS))", "COLLAPSE([Value], ROWS)"), ("CALCULATE([Value], COLLAPSEALL(ROWS))", "COLLAPSEALL([Value], ROWS)"), ("SUMX(EXPAND(ROWS), [Value])", "EXPAND(SUM([Value]), ROWS)"),
            ("COUNTROWS(EXPAND([Quarter]))", "EXPAND(COUNTROWS(v), [Quarter])"), ("EXPAND(COUNTROWS(v), ROWS, 2)", "EXPANDALL(COUNTROWS(v), ROWS)"),
            ("LOOKUP([Value], [Year], 2023, [Quarter], \"q2\")", "CALCULATE(SUM([Value]), ALL(v), [Year] = 2023, [Quarter] = \"Q2\", NOT [qt])"),
            ("LOOKUPWITHTOTALS([Value], [Year], 2023)", "CALCULATE(SUM([Value]), ALL(v), [Year] = 2023, [qt], NOT [yt])"),
            ("LOOKUPWITHTOTALS([Value], [Quarter], \"Q1\")", "BLANK()"), ("LOOKUP([Value], [Year], 1999)", "BLANK()"), ("LOOKUP([Value], [Year], 2023, EXPLICIT)", "LOOKUP([Value], [Year], 2023)"),
            ("ISATLEVEL([Quarter])", "NOT [qt]"), ("PREVIOUS([Value], COLUMNS)", "BLANK()"), ("RUNNINGSUM([Value], COLUMNS)", "[Value]"), ("COLLAPSE([Value], COLUMNS)", "[Value]"), ("LAST([Value], ROWS COLUMNS)", "LAST([Value])"),
        })
        {
            Is($"{one} as {other}", Column(model, $"DEFINE {Years} COLUMN v[x] = {other} EVALUATE v"), Column(model, $"DEFINE {Years} COLUMN v[x] = {one} EVALUATE v"));
        }
        // INFERRED finds the category of a product, which a product decides; EXPLICIT leaves that of the cell.
        const string goods = "TABLE v = SUMMARIZECOLUMNS(Categories[Category], Products[Product], \"Value\", [Pieces sold]) WITH VISUAL SHAPE AXIS ROWS GROUP [Category] GROUP [Product]";
        foreach (var (one, other) in new[]
        {
            ("LOOKUP([Value], [Product], \"Saw\", INFERRED)", "CALCULATE(SUM([Value]), ALL(v), [Product] = \"Saw\")"),
            ("LOOKUP([Value], [Product], \"Saw\")", "VAR c = [Category] RETURN CALCULATE(SUM([Value]), ALL(v), [Product] = \"Saw\", [Category] == c)"),
        })
        {
            Is($"{one} as {other}", Column(model, $"DEFINE {goods} COLUMN v[x] = {other} EVALUATE v"), Column(model, $"DEFINE {goods} COLUMN v[x] = {one} EVALUATE v"));
        }
        // Calculations use one another in any order, and measures and the query the whole table.
        Is("in any order", Column(model, $"DEFINE {Years} COLUMN v[x] = [Value] * 2 + 1 EVALUATE v"), Column(model, $"DEFINE {Years} COLUMN v[x] = [y] + 1 COLUMN v[y] = [z] * 2 COLUMN v[z] = [Value] EVALUATE SELECTCOLUMNS(v, \"x\", [x])"));
        Is("a measure of the table", Column(model, "EVALUATE ADDCOLUMNS(FILTER(VALUES(Dates[Year]), Dates[Year] IN {2022, 2023}), \"x\", [Pieces sold] * 2)"),
            Column(model, $"DEFINE MEASURE v[Twice] = CALCULATE(SUM(v[x]), v[qt], NOT v[yt]) {Years} COLUMN v[x] = [Value] * 2 EVALUATE ADDCOLUMNS(CALCULATETABLE(VALUES(v[Year]), NOT v[yt]), \"x\", [Twice])"));
        // A table without a shape whose columns have its name is one of the model for the query; its calculated columns see the model.
        Is("a table of the query", Column(model, "EVALUATE SUMMARIZECOLUMNS(Products[Color], \"x\", [Pieces sold])"),
            Column(model, "DEFINE TABLE t = SUMMARIZECOLUMNS(Products[Color], Dates[Year], \"n\", [Pieces sold]) MEASURE t[m] = SUM(t[n]) EVALUATE SUMMARIZECOLUMNS(t[Color], \"x\", [m])"));
        Is("a column of it", Column(model, "EVALUATE ADDCOLUMNS(VALUES(Products[Color]), \"x\", CALCULATE([Pieces sold], ALL(Products)))"),
            Column(model, "DEFINE TABLE t = VALUES(Products[Color]) COLUMN t[x] = [Pieces sold] EVALUATE t"));

        foreach (var (formula, error) in new[]
        {
            ("[Total]", DaxError.Name), ("SUM(Sales[Qty])", DaxError.Name), ("[x] + 1", DaxError.Circle), ("PREVIOUS([Value] + 1)", DaxError.Meaning), ("PREVIOUS([Value], PARTITIONBY([Year]))", DaxError.Meaning),
            ("RUNNINGSUM([Value], ROWS, COLUMNS)", DaxError.Meaning), ("MOVINGAVERAGE([Value], 0)", DaxError.Meaning), ("MOVINGAVERAGE([Value], [Value])", DaxError.Meaning), ("COLLAPSE([Value])", DaxError.Meaning),
            ("COLLAPSE([Value], [Value])", DaxError.Meaning), ("COLLAPSEALL([Value], [Year])", DaxError.Meaning), ("EXPAND([Value], ROWS)", DaxError.Value), ("ISATLEVEL([Value])", DaxError.Meaning),
            ("LOOKUP([Value], [Year])", DaxError.Meaning), ("LOOKUP([Value], [Year], \"x\")", DaxError.Meaning), ("LOOKUP([Value], [Year], 2022, [Year], 2023)", DaxError.Meaning),
            ("LOOKUPWITHTOTALS([Value], [Year], 2022, INFERRED)", DaxError.Meaning), ("RANGE(1)", DaxError.Meaning),
        })
        {
            Is(formula, $"{error}", Column(model, $"DEFINE {Years} COLUMN v[x] = {formula} EVALUATE v"));
        }
        foreach (var function in new[] { "FIRST([Total])", "LAST(Sales[Qty])", "PREVIOUS([Total])", "RUNNINGSUM(Sales[Qty])", "COUNTROWS(RANGE(1))", "COLLAPSE([Total], ROWS)", "ISATLEVEL(Dates[Year])", "LOOKUP([Total], Dates[Year], 2023)" })
            Is(function, $"{DaxError.Meaning}", Column(model, $"EVALUATE ADDCOLUMNS(VALUES(Dates[Year]), \"x\", {function})"));
        foreach (var (shape, error) in new[]
        {
            ("AXIS ROWS GROUP [Value], [Value]", DaxError.Meaning), ("AXIS ROWS GROUP [x]", DaxError.Name), ("AXIS ROWS GROUP [Value] TOTAL [Value]", DaxError.Meaning), ("AXIS ROWS GROUP [Value] AXIS ROWS GROUP [Value]", DaxError.Meaning),
            ("AXIS UP GROUP [Value]", DaxError.Syntax), ("", DaxError.Syntax), ("AXIS ROWS GROUP [Value] DENSIFY \"value\"", DaxError.Meaning),
        })
        {
            Is(shape, $"{error}", Column(model, $"DEFINE TABLE d = {{1, 3}} WITH VISUAL SHAPE {shape} EVALUATE d"));
        }
    }

    /// <summary>What the last column of a table has, or what kind of error there is instead.</summary>
    static string Column(DataModel model, string query)
    {
        try
        {
            var rows = model.Evaluate(query);
            return string.Join(" | ", Enumerable.Range(0, rows.Rows).Select(r => rows.Error(r, rows.Columns.Count - 1)?.Error.ToString() ?? rows.Text(r, rows.Columns.Count - 1)));
        }
        catch (DaxException e)
        {
            return $"{e.Error}";
        }
    }
}
