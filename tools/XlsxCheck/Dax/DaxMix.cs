using System.Diagnostics;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// Formulas put together by chance over the model star: iterations in filters in iterations, as nobody would write them. What the engine calculates
/// for many rows and cells at once is held against the same calculated one by one; as questions they can be put to Excel too.
/// </summary>
public sealed class DaxMix(int seed)
{
    readonly Random random = new(seed);
    int names;

    /// <summary>Columns a formula can name in a row, those of numbers and those of texts.</summary>
    sealed record Row(string[] Numbers, string[] Texts)
    {
        public static readonly Row None = new([], []);
        public Row And(Row other) => new([.. Numbers, .. other.Numbers], [.. Texts, .. other.Texts]);
    }

    static readonly (string Table, Row Row)[] Tables =
    [
        ("Sales", new(["Sales[Qty]", "Sales[Amount]", "Sales[Discount]", "Sales[ProductKey]"], ["Sales[Note]"])),
        ("Products", new(["Products[Price]", "Products[Weight]", "Products[ProductKey]"], ["Products[Color]", "Products[Product]"])),
        ("Customers", new(["Customers[Limit]", "Customers[CustomerKey]"], ["Customers[Name]", "Customers[Region]"])),
        ("Dates", new(["Dates[Year]", "Dates[MonthNo]", "Dates[Weekday]"], ["Dates[Month]", "Dates[Quarter]"])),
        ("Categories", new(["Categories[CategoryKey]"], ["Categories[Category]"])),
        ("Regions", new(["Regions[Order]"], ["Regions[Region]", "Regions[Country]"])),
        ("Returns", new(["Returns[Pieces]"], ["Returns[Reason]"])),
        ("Budget", new(["Budget[Planned]", "Budget[Year]"], [])),
    ];

    /// <summary>Columns to group and filter by, with some of their values.</summary>
    static readonly (string Name, bool IsText, string[] Values)[] Columns =
    [
        ("Products[Color]", true, ["\"Red\"", "\"Blue\"", "\"red\"", "\"Brown\"", "\"None\""]),
        ("Categories[Category]", true, ["\"Tools\"", "\"Toys\"", "\"Garden\""]),
        ("Customers[Name]", true, ["\"Bob\"", "\"Ann\"", "\"Cid\""]),
        ("Customers[Region]", true, ["\"North\"", "\"South\""]),
        ("Regions[Country]", true, ["\"Spain\"", "\"Norway\""]),
        ("Dates[Year]", false, ["2022", "2023", "2024"]),
        ("Dates[MonthNo]", false, ["1", "6", "12"]),
        ("Dates[Quarter]", true, ["\"Q1\"", "\"Q3\""]),
        ("Products[Price]", false, ["10", "25", "99.5"]),
        ("Sales[Qty]", false, ["1", "3", "5"]),
        ("Sales[Note]", true, ["\"\"", "\"gift\""]),
    ];

    static readonly string[] Measures = ["[Total]", "[Pieces sold]", "[Orders]", "[Pieces back]", "[Plan]", "[Average price]"];

    T One<T>(params T[] of) => of[random.Next(of.Length)];

    string Name() => $"c{++names}";

    // ---- Numbers

    string Number(int depth, Row row)
    {
        if (depth <= 0 || random.Next(5) == 0)
        {
            return random.Next(8) switch
            {
                0 => One("1", "2", "0.5", "3", "10", "BLANK()"),
                1 or 2 when row.Numbers.Length > 0 => One(row.Numbers),
                3 => One("SUM(Sales[Qty])", "COUNTROWS(Sales)", "DISTINCTCOUNT(Sales[CustomerKey])", "MAX(Sales[Qty])", "SUM(Sales[Discount])", "COUNTROWS(Returns)"),
                4 => One("COUNTROWS(Products)", "MAX(Products[Price])", "COUNTROWS(VALUES(Products[Color]))", "MIN(Dates[MonthNo])", "COUNTROWS(Customers)", "COUNTROWS(Dates)"),
                _ => One(Measures),
            };
        }
        switch (random.Next(23))
        {
            case 0:
            case 1:
                return $"({Number(depth - 1, row)} {One("+", "-", "*")} {Number(depth - 1, row)})";
            case 20:
                return $"{One("TOTALYTD", "TOTALQTD", "TOTALMTD")}({Number(depth - 1, row)}, Dates[Date])";
            case 21:
                {
                    var (table, own) = Table(depth - 1, row);
                    return own.Texts.Length == 0 ? $"COUNTROWS({table})" : $"LEN(CONCATENATEX({table}, {One(own.Texts)}, \",\"))";
                }
            case 22:
                {
                    // A table that belongs to the row at hand, and what a row of it belongs to.
                    var (one, many, related) = One(("Products", "Sales", "Customers[Limit]"), ("Customers", "Sales", "Products[Price]"), ("Dates", "Returns", "Products[Weight]"), ("Categories", "Products", "Categories[CategoryKey]"));
                    return $"SUMX({one}, {One("SUMX", "MAXX", "COUNTX")}(RELATEDTABLE({many}), {One($"RELATED({related})", Number(depth - 2, row))}))";
                }
            case 2:
                return $"DIVIDE({Number(depth - 1, row)}, {Number(depth - 1, row)})";
            case 3:
                return $"IF({Truth(depth - 1, row)}, {Number(depth - 1, row)}, {Number(depth - 1, row)})";
            case 4:
                return $"IF({Truth(depth - 1, row)}, {Number(depth - 1, row)})";
            case 5:
            case 6:
            case 7:
            case 8:
                return $"CALCULATE({Number(depth - 1, Row.None.And(row))}{Filters(depth - 1, row)})";
            case 9:
            case 10:
            case 11:
            case 12:
                {
                    var (table, own) = Table(depth - 1, row);
                    return $"{One("SUMX", "SUMX", "MAXX", "MINX", "COUNTX", "AVERAGEX")}({table}, {Number(depth - 1, own.And(row))})";
                }
            case 13:
                return $"COUNTROWS({Table(depth - 1, row).Text})";
            case 14:
                {
                    var name = Name();
                    return $"(VAR {name} = {Number(depth - 1, row)} RETURN {Number(depth - 1, row.And(new([name], [])))})";
                }
            case 15:
                {
                    var name = Name();
                    var (table, own) = Table(depth - 1, row);
                    return $"(VAR {name} = {table} RETURN {One($"COUNTROWS({name})", $"CALCULATE({One(Measures)}, {name})", $"SUMX({name}, {Number(depth - 2, own.And(row))})")})";
                }
            case 16:
                {
                    var (table, own) = Table(depth - 1, row);
                    return $"RANKX({table}, {Number(depth - 1, own.And(row))}{One("", ", , ASC", ", , DESC, DENSE")})";
                }
            case 17:
                return $"SWITCH(TRUE(), {Truth(depth - 1, row)}, {Number(depth - 1, row)}, {Truth(depth - 1, row)}, {Number(depth - 1, row)}, {Number(depth - 1, row)})";
            case 18:
                return $"-{Number(depth - 1, row)}";
            default:
                return $"IFERROR({Number(depth - 1, row)}, {Number(depth - 2, row)})";
        }
    }

    // ---- Conditions and texts

    string Truth(int depth, Row row)
    {
        switch (random.Next(9))
        {
            case 0 when row.Texts.Length > 0:
                return $"{One(row.Texts)} {One("=", "<>", "<", ">=")} {One("\"Red\"", "\"Bob\"", "\"M\"", "\"\"")}";
            case 1:
                return $"{One("ISFILTERED", "HASONEVALUE", "ISCROSSFILTERED", "HASONEFILTER")}({One(Columns).Name})";
            case 2:
                return $"ISBLANK({Number(depth - 1, row)})";
            case 3 when depth > 0:
                return $"({Truth(depth - 1, row)} {One("&&", "||")} {Truth(depth - 1, row)})";
            case 4 when depth > 0:
                return $"NOT({Truth(depth - 1, row)})";
            case 5 when depth > 0:
                return $"ISEMPTY({Table(depth - 1, row).Text})";
            case 6 when row.Numbers.Length > 0:
                return $"{One(row.Numbers)} IN {{1, 3, 5, 2023, 25}}";
            case 7 when depth > 0:
                {
                    var column = One(Columns);
                    return $"IF(HASONEVALUE({column.Name}), VALUES({column.Name})) = {One(column.Values)}";
                }
            default:
                return $"{Number(depth - 1, row)} {One("=", "<>", "<", "<=", ">", ">=")} {(random.Next(2) == 0 ? One("0", "3", "100", "2022") : Number(depth - 1, row))}";
        }
    }

    // ---- Tables

    (string Text, Row Row) Table(int depth, Row row)
    {
        if (depth <= 0 || random.Next(3) == 0)
        {
            if (random.Next(2) == 0)
            {
                var (table, own) = One(Tables);
                return random.Next(4) switch { 0 => ($"ALL({table})", own), 1 => ($"VALUES({table})", own), _ => (table, own) };
            }
            return Column(One("VALUES", "VALUES", "DISTINCT", "ALL", "ALLSELECTED"));
        }
        switch (random.Next(18))
        {
            case 0:
            case 1:
            case 2:
                {
                    var (table, own) = Table(depth - 1, row);
                    return ($"FILTER({table}, {Truth(depth - 1, own.And(row))})", own);
                }
            case 14:
                {
                    var column = One(Columns);
                    return ($"{One("UNION", "INTERSECT", "EXCEPT")}({One("ALL", "VALUES")}({column.Name}), {One($"VALUES({column.Name})", $"FILTER(ALL({column.Name}), {Truth(depth - 1, Of(column).And(row))})")})", Of(column));
                }
            case 15:
                return Values(depth, row);
            case 16:
                {
                    var column = One(Columns);
                    return ($"{One("FIRSTNONBLANK", "LASTNONBLANK")}({column.Name}, {Number(depth - 1, Of(column).And(row))})", Of(column));
                }
            case 17:
                return (One("DATEADD(Dates[Date], -1, YEAR)", "DATEADD(Dates[Date], 1, QUARTER)", "PARALLELPERIOD(Dates[Date], -1, MONTH)", "DATESBETWEEN(Dates[Date], DATE(2022, 5, 1), DATE(2023, 6, 30))", "DATESINPERIOD(Dates[Date], DATE(2023, 3, 31), -3, MONTH)",
                    "TREATAS(VALUES(Dates[Year]), Budget[Year])"), Row.None);
            case 3:
            case 4:
                {
                    var (table, own) = Table(depth - 1, row);
                    var name = Name();
                    return ($"ADDCOLUMNS({table}, \"{name}\", {Number(depth - 1, own.And(row))})", own.And(new([$"[{name}]"], [])));
                }
            case 5:
                {
                    var (table, own) = Table(depth - 1, row);
                    return ($"TOPN({One("1", "2", "3", "5")}, {table}, {Number(depth - 1, own.And(row))}{One("", ", ASC")})", own);
                }
            case 6:
                {
                    var (table, own) = Table(depth - 1, row);
                    return ($"CALCULATETABLE({table}{Filters(depth - 1, row)})", own);
                }
            case 7:
                {
                    var (one, other) = (One(Columns), One(Columns));
                    if (one.Name.Split('[')[0] == other.Name.Split('[')[0])
                        return Column("VALUES");
                    return ($"CROSSJOIN(VALUES({one.Name}), {One("VALUES", "ALL")}({other.Name}))", Of(one).And(Of(other)));
                }
            case 8:
                {
                    var (one, other) = (One(Columns), One(Columns));
                    return one.Name == other.Name ? ($"SUMMARIZE(Sales, {one.Name})", Of(one)) : ($"SUMMARIZE(Sales, {one.Name}, {other.Name})", Of(one).And(Of(other)));
                }
            case 11:
            case 12:
                {
                    var (table, columns) = Rows(depth - 1, row);
                    var (one, other) = (One(columns), One(columns));
                    var name = Name();
                    return ($"SUMMARIZE({table}, {one.Name}{(one.Name == other.Name ? "" : ", " + other.Name)}, \"{name}\", {Number(depth - 1, row)})", Of(one).And(new([$"[{name}]"], [])));
                }
            case 9:
                return ($"{One("DATESYTD", "DATESMTD", "SAMEPERIODLASTYEAR", "PREVIOUSMONTH", "LASTDATE", "NEXTYEAR")}(Dates[Date])", Row.None);
            case 10:
                {
                    var (one, other) = (One(Columns), One(Columns));
                    return ($"GENERATE(VALUES({one.Name}), SELECTCOLUMNS({(one.Name == other.Name ? "Budget" : $"CALCULATETABLE(VALUES({other.Name}))")}, \"{Name()}\", {Number(depth - 2, row.And(Of(one)))}))",
                        Of(one).And(new([$"[c{names}]"], [])));
                }
            default:
                return Column(One("VALUES", "DISTINCT", "ALL"));
        }
    }

    /// <summary>Some values of one or two columns.</summary>
    (string Text, Row Row) Values(int depth, Row row)
    {
        var (one, other) = (One(Columns), One(Columns));
        if (one.Name == other.Name)
            return ($"TREATAS({{{One(one.Values)}, {One(one.Values)}}}, {one.Name})", Of(one));
        var both = Of(one).And(Of(other));
        if (one.Name.Split('[')[0] == other.Name.Split('[')[0] && random.Next(2) == 0)
            return ($"FILTER(ALL({one.Name}, {other.Name}), {Truth(Math.Min(depth - 1, 1), both.And(row))})", both);
        return ($"TREATAS({{({One(one.Values)}, {One(other.Values)}), ({One(one.Values)}, {One(other.Values)}), ({One(one.Values)}, {One(other.Values)})}}, {one.Name}, {other.Name})", both);
    }

    /// <summary>Some rows of a table and the columns they can be grouped by: its own and those of tables they belong to.</summary>
    (string Text, (string Name, bool IsText, string[] Values)[] Columns) Rows(int depth, Row row)
    {
        string[] reached = ["Products", "Categories", "Dates"];
        var table = One("Sales", "Sales", "Sales", "Products", "Returns");
        var own = Array.Find(Tables, t => t.Table == table).Row;
        (string Name, bool IsText, string[] Values)[] columns = [.. Columns.Where(c => c.Name.Split('[')[0] is var from && (table == "Sales" || from != "Dates" || table == "Returns") && (from == table || table == "Sales" || reached.Contains(from)))];
        var text = random.Next(7) switch
        {
            0 or 1 => $"FILTER({table}, {One(own.Numbers)} {One(">", "<=")} {One("3", "5", "10")})",
            2 => $"FILTER({table}, {Truth(Math.Max(depth - 1, 0), own.And(row))})",
            3 => $"CALCULATETABLE({table}{Filters(Math.Max(depth - 1, 0), row)})",
            4 => One($"ALL({table})", $"ALLSELECTED({table})", $"TOPN(5, {table}, {One(own.Numbers)})"),
            _ => table,
        };
        return (text, columns);
    }

    (string, Row) Column(string function)
    {
        var column = One(Columns);
        return ($"{function}({column.Name})", Of(column));
    }

    static Row Of((string Name, bool IsText, string[] Values) column) => column.IsText ? new Row([], [column.Name]) : new Row([column.Name], []);

    // ---- Filters of a CALCULATE

    string Filters(int depth, Row row) => string.Concat(Enumerable.Range(0, random.Next(1, 3)).Select(_ => ", " + Filter(depth, row)));

    string Filter(int depth, Row row)
    {
        var column = One(Columns);
        switch (random.Next(14))
        {
            case 0:
            case 1:
            case 2:
                return $"{column.Name} {(column.IsText ? One("=", "<>") : One("=", "<", ">="))} {One(column.Values)}";
            case 3:
                return $"KEEPFILTERS({column.Name} = {One(column.Values)})";
            case 4:
                return $"ALL({One(Tables).Table})";
            case 5:
                return $"ALL({column.Name})";
            case 6:
                return $"VALUES({column.Name})";
            case 7:
                return One("ALLSELECTED()", $"ALLSELECTED({One(Tables).Table})", $"ALLSELECTED({column.Name})");
            case 8:
                return $"ALLEXCEPT({column.Name.Split('[')[0]}, {column.Name})";
            case 9:
                return $"{One("DATESYTD", "DATESQTD", "SAMEPERIODLASTYEAR", "PREVIOUSYEAR", "NEXTMONTH")}(Dates[Date])";
            case 10:
                return "USERELATIONSHIP(Sales[ShipDate], Dates[Date])";
            case 11:
                return $"CROSSFILTER(Sales[ProductKey], Products[ProductKey], {One("BOTH", "NONE", "ONEWAY")})";
            default:
                return Table(depth, row).Text;
        }
    }

    // ---- Queries

    /// <summary>The next query, without EVALUATE before it.</summary>
    public string Next()
    {
        names = 0;
        switch (random.Next(6))
        {
            case 0:
                return $"ROW(\"x\", {Number(4, Row.None)})";
            case 1:
            case 2:
                {
                    var (table, own) = Table(1, Row.None);
                    return $"ADDCOLUMNS({table}, \"x\", {Number(3, own)})";
                }
            case 3:
                return $"FILTER({Table(2, Row.None).Text}, {Truth(3, Row.None)})";
            default:
                {
                    var columns = Enumerable.Range(0, random.Next(1, 4)).Select(_ => One(Columns).Name).Distinct().ToArray();
                    var filter = string.Concat(Enumerable.Range(0, Math.Max(random.Next(5) - 2, 0)).Select(_ => ", " + Kept(random.Next(3) switch
                    {
                        0 => Table(1, Row.None).Text,
                        1 => Rows(1, Row.None).Text,
                        _ => Values(1, Row.None).Text,
                    })));
                    return $"SUMMARIZECOLUMNS({string.Join(", ", columns)}{filter}, \"x\", {Number(3, Row.None)}, \"y\", {One(Measures)})";
                }
        }
    }

    string Kept(string table) => random.Next(8) == 0 ? $"KEEPFILTERS({table})" : table;

    /// <summary>Those that are good as questions: not too long, and neither an error nor too many rows to look at.</summary>
    public IEnumerable<string> Short(DataModel model)
    {
        while (true)
        {
            var query = Next();
            if (query.Length > 400)
                continue;
            DaxTable? table = null;
            using var end = new CancellationTokenSource(TimeSpan.FromSeconds(2));
            try
            {
                table = model.Evaluate("EVALUATE " + query, null, new DaxOptions { Cancellation = end.Token });
            }
            catch (Exception e) when (e is DaxException or OperationCanceledException)
            {
            }
            if (table is { Rows: > 0 and <= 30 })
                yield return query;
        }
    }

    /// <summary>Calculates formulas in all ways (<see cref="DaxCheck.Ways"/>) and names those where the results differ.</summary>
    /// <param name="seconds">How long one may take; those that take longer count for nothing.</param>
    /// <returns>How many were calculated, how many of them gave an error, and how many differed.</returns>
    public (int Asked, int Errors, int Apart) Run(int count, DataModel model, Action<string> tell, double seconds = 4)
    {
        var (asked, errors, apart) = (0, 0, 0);
        for (var i = 0; i < count; i++)
        {
            var query = Next();
            var watch = Stopwatch.StartNew();
            if (Ask(new DaxOptions()) is not { } many)
                continue;
            asked++;
            errors += many.StartsWith("error", StringComparison.Ordinal) ? 1 : 0;
            foreach (var (way, options) in DaxCheck.Ways)
            {
                if (Ask(options) is not { } other || DaxCheck.Same(other, many))
                    continue;
                apart++;
                tell($"{query}\n    {way} {other}\n    at once    {many}");
            }

            string? Ask(DaxOptions options)
            {
                using var end = new CancellationTokenSource(TimeSpan.FromSeconds(seconds));
                try
                {
                    return DaxCheck.Line(model.Evaluate("EVALUATE " + query, null, new DaxOptions { OneByOne = options.OneByOne, MostCells = options.MostCells, Cancellation = end.Token }), false);
                }
                catch (DaxException e)
                {
                    // A formula that cannot be read says nothing about calculating.
                    return e.Error == DaxError.Value ? "error value" : e.Error is DaxError.Limit ? null : "error formula " + e.Message;
                }
                catch (OperationCanceledException)
                {
                    return null;
                }
            }
        }
        return (asked, errors, apart);
    }
}
