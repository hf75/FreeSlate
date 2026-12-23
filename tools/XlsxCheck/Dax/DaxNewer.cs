using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// Functions that newer engines have and the one in Excel does not: nobody here can be asked what they give. They are held against their
/// documentation, by the same said with older functions, and window functions against rows that are counted one after the other.
/// </summary>
public sealed class DaxNewer : SmallSteps
{
    public override string Name => "dax, newer functions";

    public override void Run(string folder)
    {
        var model = DaxBook.Read("star").Build();
        foreach (var (newer, older) in Pairs)
            Same(model, newer, older);
        Windows(model);
        foreach (var wrong in Wrong)
            Refused<DaxException>(wrong, () => model.Evaluate("EVALUATE " + wrong));
    }

    /// <summary>Two tables that have the same rows, in whatever order.</summary>
    static readonly (string Newer, string Older)[] Pairs =
    [
        ("INDEX(1, ALL(Regions[Region]))", "TOPN(1, ALL(Regions[Region]), Regions[Region], ASC)"),
        ("INDEX(-1, ALL(Regions[Region]))", "TOPN(1, ALL(Regions[Region]), Regions[Region], DESC)"),
        ("INDEX(0, ALL(Regions[Region]))", "FILTER(ALL(Regions[Region]), FALSE())"),
        ("INDEX(BLANK(), ALL(Regions[Region]))", "FILTER(ALL(Regions[Region]), FALSE())"),
        ("INDEX(7, ALL(Regions[Region]))", "FILTER(ALL(Regions[Region]), FALSE())"),
        ("INDEX(2, Products, ORDERBY(Products[Price], DESC))", "EXCEPT(TOPN(2, Products, Products[Price], DESC), TOPN(1, Products, Products[Price], DESC))"),
        // Without a row at hand each part gives its row.
        ("INDEX(1, Products, ORDERBY(Products[Price]), PARTITIONBY(Products[CategoryKey]))",
            "FILTER(Products, Products[Price] = CALCULATE(MIN(Products[Price]), ALLEXCEPT(Products, Products[CategoryKey])))"),
        // Only the parts that the filters leave to see.
        ("CALCULATETABLE(INDEX(1, ALL(Products), ORDERBY(Products[Price]), PARTITIONBY(Products[Color])), Products[Product] IN {\"Saw\", \"Ball\"})",
            "FILTER(ALL(Products), Products[Product] IN {\"Kite\", \"Apple\"})"),
        ("CALCULATETABLE(OFFSET(1, ALL(Regions[Region])), Regions[Region] IN {\"Centre\", \"North\"})", "FILTER(ALL(Regions[Region]), Regions[Region] IN {\"East\", \"South\"})"),
        ("CALCULATETABLE(WINDOW(-1, REL, 1, REL, ALL(Dates[Year])), Dates[Year] = 2023)", "FILTER(ALL(Dates[Year]), Dates[Year] >= 2022)"),
        ("ADDCOLUMNS(VALUES(Dates[Year]), \"x\", CALCULATE([Total], OFFSET(-1, ALL(Dates[Year]))))",
            "ADDCOLUMNS(VALUES(Dates[Year]), \"x\", IF(NOT ISBLANK(Dates[Year]), CALCULATE([Total], TOPN(1, FILTER(ALL(Dates[Year]), Dates[Year] < EARLIER(Dates[Year])), Dates[Year], DESC))))"),
        ("SUMMARIZECOLUMNS(Dates[Year], Products[Color], \"x\", CALCULATE([Total], OFFSET(1, ALLSELECTED(Dates[Year]))))",
            "FILTER(ADDCOLUMNS(CROSSJOIN(ALL(Dates[Year]), ALL(Products[Color])), \"x\", VAR y = IF(ISBLANK(Dates[Year]), 2021, Dates[Year]) RETURN CALCULATE([Total], Dates[Year] = y + 1)), NOT ISBLANK([x]))"),
        ("SUMMARIZECOLUMNS(Dates[Year], Dates[MonthNo], \"x\", CALCULATE([Total], WINDOW(1, ABS, 0, REL, ALLSELECTED(Dates[Year], Dates[MonthNo]), ORDERBY(Dates[MonthNo]), , PARTITIONBY(Dates[Year]))))",
            "FILTER(ADDCOLUMNS(ALL(Dates[Year], Dates[MonthNo]), \"x\", VAR y = Dates[Year] VAR m = Dates[MonthNo] RETURN CALCULATE([Total], ALL(Dates), Dates[MonthNo] <= m, Dates[Year] == y)), NOT ISBLANK([x]))"),
        ("SUMMARIZECOLUMNS(Dates[Year], Dates[MonthNo], TREATAS({2, 5, 7}, Dates[MonthNo]), \"x\", CALCULATE([Total], WINDOW(1, ABS, 0, REL, ORDERBY(Dates[MonthNo]), PARTITIONBY(Dates[Year]))))",
            "FILTER(ADDCOLUMNS(FILTER(ALL(Dates[Year], Dates[MonthNo]), Dates[MonthNo] IN {2, 5, 7}), \"x\", VAR y = Dates[Year] VAR m = Dates[MonthNo] RETURN CALCULATE([Total], ALL(Dates), Dates[MonthNo] <= m, Dates[MonthNo] IN {2, 5, 7}, Dates[Year] == y)), NOT ISBLANK([x]))"),
        ("ADDCOLUMNS(ALL(Products[Color]), \"r\", RANK(SKIP, ALL(Products[Color]), ORDERBY([Orders], DESC)))", "ADDCOLUMNS(ALL(Products[Color]), \"r\", RANKX(ALL(Products[Color]), [Orders], , DESC, Skip))"),
        ("ADDCOLUMNS(ALL(Products[Color]), \"r\", RANK(DENSE, ALL(Products[Color]), ORDERBY([Orders], DESC)))", "ADDCOLUMNS(ALL(Products[Color]), \"r\", RANKX(ALL(Products[Color]), [Orders], , DESC, Dense))"),
        ("SUMMARIZECOLUMNS(Products[Color], ROLLUPADDISSUBTOTAL(Customers[Region], \"s\"), \"r\", RANK(ORDERBY(Products[Color], ASC)))",
            "ADDCOLUMNS(SUMMARIZECOLUMNS(Products[Color], ROLLUPADDISSUBTOTAL(Customers[Region], \"s\")), \"r\", RANKX(ALL(Products[Color]), Products[Color], , ASC, Skip))"),
        // Of a total no single place: a blank.
        ("ROW(\"r\", RANK(ALL(Products[Color])), \"n\", ROWNUMBER(ALL(Products[Color])))", "ROW(\"r\", BLANK(), \"n\", BLANK())"),
        ("CALCULATETABLE(ROW(\"r\", RANK(ALL(Products[Color])), \"n\", ROWNUMBER(ALL(Products[Color]))), Products[Color] = \"Red\")",
            "ROW(\"r\", COUNTROWS(FILTER(ALL(Products[Color]), Products[Color] <= \"Red\")), \"n\", COUNTROWS(FILTER(ALL(Products[Color]), Products[Color] <= \"Red\")))"),
        // The row is found by the columns of MATCHBY, so that others may be given anew.
        ("ADDCOLUMNS(SELECTCOLUMNS(Products, \"Key\", Products[ProductKey]), \"x\", MAXX(OFFSET(1, Products, ORDERBY(Products[ProductKey]), MATCHBY(Products[ProductKey])), Products[Product]))",
            "ADDCOLUMNS(SELECTCOLUMNS(Products, \"Key\", Products[ProductKey]), \"x\", LOOKUPVALUE(Products[Product], Products[ProductKey], [Key] + 1))"),
        ("ADDCOLUMNS(Sales, \"n\", ROWNUMBER(Sales, ORDERBY(Sales[OrderDate]), PARTITIONBY(Sales[CustomerKey]), MATCHBY(Sales[SaleKey])))",
            "ADDCOLUMNS(Sales, \"n\", COUNTROWS(FILTER(Sales, Sales[CustomerKey] == EARLIER(Sales[CustomerKey]) && (Sales[OrderDate] < EARLIER(Sales[OrderDate]) || Sales[OrderDate] = EARLIER(Sales[OrderDate]) && Sales[SaleKey] <= EARLIER(Sales[SaleKey])))))"),
        // A part by a column of a table the rows belong to.
        ("ADDCOLUMNS(Sales, \"n\", ROWNUMBER(Sales, ORDERBY(Sales[SaleKey]), PARTITIONBY(RELATED(Products[Color]))))",
            "ADDCOLUMNS(Sales, \"n\", VAR c = RELATED(Products[Color]) RETURN COUNTROWS(FILTER(Sales, RELATED(Products[Color]) == c && Sales[SaleKey] <= EARLIER(Sales[SaleKey]))))"),
    ];

    static readonly string[] Wrong =
    [
        "INDEX(1, Products, PARTITIONBY(Products[Color]), PARTITIONBY(Products[Price]))", "INDEX(1)", "INDEX(1, ORDERBY([Total]))", "INDEX(1, ORDERBY(Products[Color], ASC, Regions[Region], ASC))",
        "OFFSET(1, ROW(\"a\", 1))", "WINDOW(1, ABS, 2, REL, ROW(\"a\", 1))", "WINDOW(1, ABS)", "ORDERBY(Products[Color])", "ROW(\"x\", PARTITIONBY(Products[Color]))", "INDEX(1, Products, ORDERBY(Products[Price], UPWARDS))",
        "INDEX(1, Products, MATCHBY(Products[ProductKey]), Products)", "INDEX(1, UNION(ROW(\"a\", 1), ROW(\"a\", 1)))", "ADDCOLUMNS(Products, \"x\", COUNTROWS(INDEX(1, ALL(Regions), PARTITIONBY(Products[Color]))))",
        "ADDCOLUMNS(Products, \"x\", MAXX(Products, MAXX(OFFSET(1, Products), Products[Price])))", "INDEX(1, ROWS)",
    ];

    void Same(DataModel model, string newer, string older)
    {
        string Rows(string table, bool single = false)
        {
            try
            {
                var made = model.Evaluate("EVALUATE " + table, null, new DaxOptions { OneByOne = single });
                return string.Join(" ", Enumerable.Range(0, made.Rows).Select(r => string.Join("|", made.Columns.Select((_, c) => made.Error(r, c)?.Error.ToString() ?? made.Text(r, c)))).Order(StringComparer.Ordinal));
            }
            catch (DaxException e)
            {
                return $"{e.Error}: {e.Message}";
            }
        }
        Is(newer, Rows(older), Rows(newer));
        Is(newer + ", one by one", Rows(older), Rows(newer, true));
    }

    // ---- Window functions, reckoned by hand

    sealed record Way(int Column, bool Descending, int Blanks);

    /// <summary>For each row of a table: which rows a window function names, and which place the row has.</summary>
    void Windows(DataModel model)
    {
        foreach (var (table, columns, key) in new[] { ("Products", new[] { "Color", "CategoryKey", "Price", "Weight" }, "ProductKey"), ("Customers", ["Region", "Limit", "Since"], "CustomerKey") })
        {
            var names = columns.Append(key).ToArray();
            var rows = model.Evaluate($"EVALUATE SELECTCOLUMNS({table}, {string.Join(", ", names.Select(n => $"\"{n}\", {table}[{n}]"))})");
            var random = new Random(5);
            for (var round = 0; round < 60; round++)
            {
                // Some columns part the rows, others sort them, and at last the key does.
                var mixed = Enumerable.Range(0, columns.Length).OrderBy(_ => random.Next()).ToArray();
                var parts = mixed[..random.Next(3)];
                Way[] ways = [.. mixed[parts.Length..Math.Min(columns.Length, parts.Length + random.Next(3))].Select(c => new Way(c, random.Next(2) == 0, random.Next(4)))];
                Way[] every = [.. ways, new Way(columns.Length, random.Next(2) == 0, 0)];
                var order = Said(every);
                var by = parts.Length == 0 ? "" : $", PARTITIONBY({string.Join(", ", parts.Select(p => $"{table}[{names[p]}]"))})";
                string Listed(string rows) => $"CONCATENATEX({rows}, {table}[{key}], \" \", {table}[{key}], ASC)";
                var (from, to, fromEnd, toEnd) = (random.Next(-4, 5), random.Next(-4, 5), random.Next(2) == 0, random.Next(2) == 0);
                var (delta, place) = (random.Next(-3, 4), random.Next(-5, 6));
                var ties = ways.Length == 0 ? order : Said(ways);
                var (sorted, tied) = (every, ways.Length == 0 ? every : ways);
                var made = model.Evaluate($"""
                    EVALUATE SELECTCOLUMNS({table}, "key", {table}[{key}],
                        "index", {Listed($"INDEX({place}, {table}, {order}{by})")},
                        "offset", {Listed($"OFFSET({delta}, {table}, {order}{by})")},
                        "window", {Listed($"WINDOW({from}, {(fromEnd ? "ABS" : "REL")}, {to}, {(toEnd ? "ABS" : "REL")}, {table}, {order}{by})")},
                        "number", ROWNUMBER({table}, {order}{by}), "rank", RANK(SKIP, {table}, {ties}{by}), "dense", RANK(DENSE, {table}, {ties}{by}))
                    """);
                for (var row = 0; row < rows.Rows; row++)
                {
                    int[] part = [.. Enumerable.Range(0, rows.Rows).Where(r => parts.All(p => rows[r, p].Equals(rows[row, p]))).Order(Comparer<int>.Create((a, b) => Compare(rows, sorted, a, b)))];
                    var at = Array.IndexOf(part, row);
                    var found = Enumerable.Range(0, made.Rows).First(r => made[r, 0].Equals(rows[row, columns.Length]));
                    string Keys(Func<int, bool> chosen) => string.Join(" ", part.Where((_, i) => chosen(i)).Select(r => rows[r, columns.Length].Number).Order());
                    int Edge(int number, bool isEnd) => !isEnd ? at + number : number < 0 ? part.Length + number : Math.Max(number, 1) - 1;
                    string Got(int column) => made[found, column].IsBlank ? "" : made.Text(found, column);
                    var what = $"{table} {row}, {order}{by}";
                    Is($"INDEX({place}) of {what}", Keys(i => place != 0 && i == (place > 0 ? place - 1 : part.Length + place)), Got(1));
                    Is($"OFFSET({delta}) of {what}", Keys(i => i == at + delta), Got(2));
                    Is($"WINDOW({from}, {fromEnd}, {to}, {toEnd}) of {what}", Keys(i => i >= Edge(from, fromEnd) && i <= Edge(to, toEnd)), Got(3));
                    Is($"ROWNUMBER of {what}", $"{at + 1}", Got(4));
                    var before = part.Where(r => Compare(rows, tied, r, row) < 0).ToArray();
                    Is($"RANK of {what}", $"{before.Length + 1}", Got(5));
                    var different = before.Where((r, i) => !before[..i].Any(other => Compare(rows, tied, other, r) == 0)).Count();
                    Is($"RANK(DENSE) of {what}", $"{different + 1}", Got(6));
                }
                string Said(Way[] ways) => $"ORDERBY({string.Join(", ", ways.Select(w => $"{table}[{names[w.Column]}], {(w.Descending ? "DESC" : "ASC")}{(w.Blanks switch { 1 => " BLANKS FIRST", 2 => " BLANKS LAST", 3 => " BLANKS DEFAULT", _ => "" })}"))})";
            }
        }
    }

    static int Compare(DaxTable rows, Way[] ways, int a, int b)
    {
        foreach (var way in ways)
        {
            var (one, other) = (rows[a, way.Column], rows[b, way.Column]);
            if (one.IsBlank != other.IsBlank && way.Blanks is 1 or 2)
                return one.IsBlank == (way.Blanks == 1) ? -1 : 1;
            // A blank is before nought and before every text.
            var by = one.IsBlank && other.IsBlank ? 0 : one.IsBlank ? other.Type != ModelType.Text && other.Number < 0 ? 1 : -1 : other.IsBlank ? one.Type != ModelType.Text && one.Number < 0 ? -1 : 1
                : one.Type == ModelType.Text ? string.Compare(one.Text, other.Text, StringComparison.OrdinalIgnoreCase) : one.Number.CompareTo(other.Number);
            if (by != 0)
                return way.Descending ? -by : by;
        }
        return 0;
    }
}
