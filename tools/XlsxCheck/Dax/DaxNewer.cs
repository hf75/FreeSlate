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
        foreach (var wrong in Refused)
            Refused<DaxException>(wrong, () => model.Evaluate("EVALUATE " + wrong));
        About();
    }

    /// <summary>What a model says about itself, and which functions say why they have no answer.</summary>
    void About()
    {
        var model = new DataModel { Language = 1031 };
        var sales = model.AddTable("Sales Region");
        var (day, amount) = (sales.AddColumn("Day", ModelData.From(ModelType.Date, [new DateTime(2024, 1, 5), new DateTime(2024, 1, 6), default(ModelValue)])), sales.AddColumn("Sales Amount", ModelData.From(ModelType.Currency, [ModelValue.OfMoney(100000), ModelValue.OfMoney(200000), ModelValue.OfMoney(100000)])));
        (sales.Connection, sales.Source, sales.Description) = ("Query - Sales", "Sales", "All of them");
        var days = model.AddTable("Days", "CALENDAR(DATE(2024, 1, 1), DATE(2024, 1, 31))");
        days.DateColumn = days["Date"];
        (days["Date"]!.Format, days.Hidden) = ("Short Date", true);
        var text = days.AddColumn("Name", "FORMAT([Date], \"dddd\")");
        text.SortBy = days.AddColumn("No", "WEEKDAY([Date], 2)");
        days.AddHierarchy("Week", text, days["Date"]!);
        model.Relate(day, days["Date"]!);
        var total = sales.AddMeasure("Total", "SUM('Sales Region'[Sales Amount])");
        (total.Format, total.Kpi) = ("#,0.00", new ModelKpi { Target = "50", Status = "IF([Total] < 50, -1, 1)", StatusPicture = "Three Symbols" });
        sales.AddMeasure("Double", "[Total] * 2");
        sales.AddMeasure("Refused", "SUM([Nothing])");

        Rows("tables", "SELECTCOLUMNS(INFO.TABLES(), \"n\", [Name], \"c\", [DataCategory], \"d\", [Description], \"h\", [IsHidden])", "Sales Region;;All of them;FALSE|Days;Time;;TRUE");
        Rows("columns", "SELECTCOLUMNS(NATURALINNERJOIN(SELECTCOLUMNS(INFO.TABLES(), \"t\", [ID], \"Table\", [Name]), SELECTCOLUMNS(INFO.COLUMNS(), \"t\", [TableID], \"n\", [ExplicitName] & [InferredName], \"k\", [Type], \"d\", [InferredDataType])), \"x\", [Table] & \".\" & [n], \"k\", [k], \"d\", [d])",
            "Sales Region.Day;1;9|Sales Region.Sales Amount;1;10|Days.Date;4;9|Days.Name;2;2|Days.No;2;6");
        Rows("one table", "SELECTCOLUMNS(INFO.TABLES(\"Name\", \"days\"), \"n\", [Name])", "Days");
        Rows("two restrictions", "VAR what = \"true\" RETURN SELECTCOLUMNS(INFO.VIEW.COLUMNS(), \"n\", [Name], \"by\", [SortByColumn], \"k\", [IsKey])", "Day;;FALSE|Sales Amount;;FALSE|Date;;TRUE|Name;No;FALSE|No;;FALSE");
        Rows("by a value", "SELECTCOLUMNS(INFO.COLUMNS(\"IsKey\", \"true\", \"Type\", 4), \"n\", [InferredName])", "Date");
        Rows("measures", "SELECTCOLUMNS(INFO.VIEW.MEASURES(), \"n\", [Name], \"t\", [DataType], \"s\", [State], \"k\", ISBLANK([KPIID]))", "Total;Currency;Ready;FALSE|Double;Currency;Ready;TRUE|Refused;Variant;SemanticError;TRUE");
        Rows("goals", "SELECTCOLUMNS(INFO.KPIS(), \"t\", [TargetExpression], \"p\", [StatusGraphic])", "50;Three Symbols");
        Rows("levels", "SELECTCOLUMNS(INFO.LEVELS(), \"n\", [Name], \"o\", [Ordinal])", "Name;0|Date;1");
        Rows("relationships", "SELECTCOLUMNS(INFO.VIEW.RELATIONSHIPS(), \"r\", [Relationship], \"a\", [IsActive])", "'Sales Region'[Day] *-->1 Days[Date];TRUE");
        Rows("needs", "SELECTCOLUMNS(FILTER(INFO.DEPENDENCIES(), [REFERENCED_OBJECT_TYPE] <> \"TABLE\"), \"a\", [OBJECT], \"b\", [REFERENCED_OBJECT_TYPE] & \" \" & [REFERENCED_OBJECT])",
            "Total;COLUMN Sales Amount|Total;MEASURE Total|Double;MEASURE Total|Name;COLUMN Date|No;COLUMN Date");
        Rows("a query's needs", "SELECTCOLUMNS(INFO.CALCDEPENDENCY(\"QUERY\", \"EVALUATE { [Double] }\"), \"k\", [OBJECT_TYPE], \"b\", [REFERENCED_OBJECT])", "QUERY;Double|QUERY;Total|QUERY;Sales Region|QUERY;Sales Amount");
        Rows("the model", "SELECTCOLUMNS(INFO.MODEL(), \"n\", [Name], \"c\", [Culture])", "Model;de-DE");
        Rows("none", "ROW(\"r\", COUNTROWS(INFO.ROLES()), \"f\", COUNTROWS(FILTER(INFO.FUNCTIONS(), [FUNCTION_NAME] = \"SUMX\")))", ";1");
        Rows("what is in columns", "FILTER(COLUMNSTATISTICS(), [Column Name] <> \"Date\")", "Sales Region;Day;2024-01-05;2024-01-06;3;|Sales Region;Sales Amount;10;20;2;|Days;Name;Dienstag;Sonntag;7;10|Days;No;1;7;7;");
        Rows("the rows of a table", "ROW(\"n\", COUNTROWS(TABLEOF([Date of nothing])))", null);
        Rows("a column's table", "ROW(\"n\", COUNTROWS(TABLEOF(Days[Date])), \"m\", COUNTROWS(TABLEOF([Total])))", "31;3");

        // The tables of the documentation of NAMEOF, for a column, a table and a measure.
        foreach (var (name, wanted) in new[] { ("'Sales Region'[Sales Amount]", "'Sales Region'|[Sales Amount]|-|-|'Sales Region'[Sales Amount]|[Sales Amount]|'Sales Region'"), ("Days", "'Days'|-|-|-|'Days'|'Days'|-"),
            ("[Total]", "'Sales Region'|-|[Total]|-|'Sales Region'[Total]|[Total]|'Sales Region'") })
        {
            Is(name, wanted, string.Join("|", new[] { "TABLE", "COLUMN", "MEASURE", "CALENDAR", "FULL", "SELF", "PARENT" }.Select(part => Text(model, $"NAMEOF({name}, {part})"))));
        }
        foreach (var (name, part, wanted) in new[] { ("Days", "FULL", "'Days'|Days|Days"), ("Days[No]", "FULL", "'Days'[No]|-|Days[No]"), ("[Total]", "SELF", "[Total]|Total|Total"), ("'Sales Region'", "SELF", "'Sales Region'|Sales Region|'Sales Region'"),
            ("'Sales Region'[Sales Amount]", "COLUMN", "[Sales Amount]|Sales Amount|[Sales Amount]") })
        {
            Is(name, wanted, string.Join("|", new[] { "ESCAPED", "UNESCAPED", "MINIMALLYESCAPED" }.Select(marks => Text(model, $"NAMEOF({name}, {part}, {marks})"))));
        }
        Is("a name", "'Days'[Date]", Text(model, "NAMEOF(Days[Date])"));

        foreach (var never in new[] { "STARTOFWEEK(Days[Date])", "SELECTEDMEASURENAME()", "TEXTCONTAINS(Days[Name], \"a\")", "INFO.STORAGETABLES()" })
            Is(never, DaxError.Missing, Error(() => model.Calculate($"COUNTROWS({never})")));

        void Rows(string what, string table, string? wanted)
        {
            string? got = null;
            try
            {
                var rows = model.Evaluate("EVALUATE " + table);
                got = string.Join("|", Enumerable.Range(0, rows.Rows).Select(r => string.Join(";", Enumerable.Range(0, rows.Columns.Count).Select(c => Written(rows[r, c])))));
            }
            catch (DaxException) when (wanted == null)
            {
            }
            Is(what, wanted, got);
        }

        static string Text(DataModel model, string formula)
        {
            try
            {
                return model.Calculate(formula).Text;
            }
            catch (DaxException)
            {
                return "-";
            }
        }

        static string Written(ModelValue value) => value.IsBlank ? "" : value.Type == ModelType.Date ? DateTime.FromOADate(value.Number).ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) : value.ToString();

        static DaxError? Error(Action action)
        {
            try
            {
                action();
                return null;
            }
            catch (DaxException e)
            {
                return e.Error;
            }
        }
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

    static readonly string[] Refused =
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
