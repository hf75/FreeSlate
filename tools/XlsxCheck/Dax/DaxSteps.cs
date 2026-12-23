using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// What a program does with formulas of a model beyond asking queries: values for cells of a pivot table, columns and tables that formulas give. What
/// the values are is asked of Excel elsewhere (questions/dax); here the ways to them are held against each other.
/// </summary>
public sealed class DaxSteps : SmallSteps
{
    public override string Name => "dax";

    public override void Run(string folder)
    {
        var model = DaxBook.Read("star").Build();
        Cells(model);
        Groups(model);
        Filters(model);
        Calculated();
        AtOnce(model);
        Limits(model);
    }

    static readonly string[] Formulas =
    [
        "[Total]", "[Average price]", "[Pieces back]", "[Plan]", "CALCULATE([Total], ALL(Products[Color]))", "DIVIDE([Total], CALCULATE([Total], ALLSELECTED()))",
        "CALCULATE([Total], SAMEPERIODLASTYEAR(Dates[Date]))", "COUNTROWS(Customers)", "SELECTEDVALUE(Products[Color], \"several\")", "IF(ISFILTERED(Dates[Year]), 1, 2)",
        "CALCULATE([Total], Dates[Year] = 2023)", "RANKX(ALL(Products[Color]), [Total])", "SUMX(VALUES(Dates[Year]), [Total] * 2)", "TOTALYTD([Total], Dates[Date])",
    ];

    /// <summary>Many cells in one call give what each of them gives alone.</summary>
    void Cells(DataModel model)
    {
        ModelColumn[] columns = [model["Products"]!["Color"]!, model["Dates"]!["Year"]!, model["Categories"]!["Category"]!];
        var cells = new List<ModelValue?[]>();
        foreach (var color in new ModelValue?[] { null, "Red", "Blue", "No such color", ModelValue.Blank })
        {
            foreach (var year in new ModelValue?[] { null, 2022, 2024, 1999, 2022.5 })
            {
                cells.Add([color, year, null]);
                cells.Add([color, year, cells.Count % 4 == 1 ? (ModelValue?)"Tools" : null]);
            }
        }
        DaxFilter[] common = [DaxFilter.Of("Customers[Name] <> \"Bob\"")];
        foreach (var filters in new[] { [], common })
        {
            var many = model.Cells(columns, cells, Formulas, filters);
            Is("cells", (cells.Count, Formulas.Length), (many.Rows, many.Columns.Count));
            for (var c = 0; c < cells.Count; c++)
            {
                List<DaxFilter> own = [.. filters];
                for (var i = 0; i < columns.Length; i++)
                {
                    if (cells[c][i] is { } value)
                        own.Add(DaxFilter.Of(columns[i], value));
                }
                for (var f = 0; f < Formulas.Length; f++)
                {
                    // What is selected is all of the table for many cells, and the cell itself for one.
                    if (!Formulas[f].Contains("ALLSELECTED", StringComparison.Ordinal))
                        Is($"cell {c} of {Formulas[f]}", model.Calculate(Formulas[f], own), many[c, f]);
                }
            }
        }

        // An error is one of its cell, a wrong formula has it everywhere; neither keeps others from their values.
        var some = model.Cells([columns[1]], [[2022], [null], [2023]], ["VALUES(Dates[Year])", "[No such]", "[Total] +", "[Total]"]);
        Is("one year", 2022, some[0, 0].Whole);
        Is("several years", DaxError.Value, some.Error(1, 0)!.Error);
        Is("the next year", (2023, null), (some[2, 0].Whole, some.Error(2, 0)));
        Is("shown", ("2023", "#ERROR"), (some.Text(2, 0), some.Text(1, 0)));
        Is("no such name", DaxError.Name, some.Error(0, 1)!.Error);
        Is("no formula", DaxError.Syntax, some.Error(2, 2)!.Error);
        Is("the others", null, some.Error(2, 3));
        Refused<DaxException>("one alone", () => model.Calculate("VALUES(Dates[Year])"));
        Refused<ArgumentException>("a cell with too few values", () => model.Cells(columns, [[null]], ["[Total]"]));
    }

    /// <summary>The rows of a pivot table are those of SUMMARIZECOLUMNS.</summary>
    void Groups(DataModel model)
    {
        var (color, year, category, month) = (model["Products"]!["Color"]!, model["Dates"]!["Year"]!, model["Categories"]!["Category"]!, model["Dates"]!["Month"]!);
        foreach (var columns in new ModelColumn[][] { [], [color], [year, color], [category, color], [color, category, year] })
        {
            foreach (var formula in Formulas)
            {
                var made = model.Group(columns, [formula]);
                var names = string.Concat(columns.Select(c => c + ", "));
                var asked = model.Evaluate($"EVALUATE SUMMARIZECOLUMNS({names}\"x\", {formula}){(columns.Length == 0 ? "" : $" ORDER BY {names[..^2]}")}");
                Is($"{names}{formula}", DaxCheck.Line(asked, false).Replace("[x]", $"[{formula}]", StringComparison.Ordinal), DaxCheck.Line(made, false).Replace(formula + ":", $"[{formula}]:", StringComparison.Ordinal));
            }
        }
        Is("without formulas", string.Join(" ", Rows(model.Evaluate("EVALUATE SUMMARIZECOLUMNS(Products[Color], Categories[Category]) ORDER BY Products[Color], Categories[Category]"))),
            string.Join(" ", Rows(model.Group([color, category], []))));
        month.SortBy = model["Dates"]!["MonthNo"];
        try
        {
            Is("sorted by another column", string.Join(" ", Enumerable.Range(1, 12).Select(m => model.Calculate($"CALCULATE(VALUES(Dates[Month]), Dates[MonthNo] = {m})").Text)),
                string.Join(" ", Rows(model.Group([month], [])).Where(r => r.Length > 0)));
        }
        finally
        {
            month.SortBy = null;
        }
        // A cell with an error is one with something in it.
        var wrong = model.Group([year], ["IF([Total] > 5000, ERROR(\"much\"), BLANK())", "[No such]"]);
        Is("only cells with something", true, wrong.Rows is > 0 and < 3);
        Is("its error", DaxError.Value, wrong.Error(0, 1)!.Error);
    }

    static IEnumerable<string> Rows(DaxTable table) => Enumerable.Range(0, table.Rows).Select(r => string.Join("|", table.Columns.Select((_, c) => table.Text(r, c))));

    /// <summary>Filters from outside are those of a CALCULATE around the formula.</summary>
    void Filters(DataModel model)
    {
        var (color, year, price) = (model["Products"]!["Color"]!, model["Dates"]!["Year"]!, model["Products"]!["Price"]!);
        Is("two values", model.Calculate("CALCULATE([Total], Products[Color] IN {\"Red\", \"Blue\"})"), model.Calculate("[Total]", [DaxFilter.Of(color, "red", "Blue", "None")]));
        Is("no value", true, model.Calculate("[Total]", [DaxFilter.Of(color)]).IsBlank);
        Is("a value of another type", model.Calculate("CALCULATE([Total], Dates[Year] = 2023)"), model.Calculate("[Total]", [DaxFilter.Of(year, "2023")]));
        Is("no value of the type", true, model.Calculate("[Total]", [DaxFilter.Of(year, "soon")]).IsBlank);
        Is("values together", model.Calculate("CALCULATE([Total], TREATAS({(\"Red\", 2022), (\"Blue\", 2023)}, Products[Color], Dates[Year]))"),
            model.Calculate("[Total]", [DaxFilter.Of([color, year], [["Red", 2022], ["Blue", 2023]])]));
        Is("written", model.Calculate("CALCULATE([Total], Products[Price] > 10, USERELATIONSHIP(Sales[ShipDate], Dates[Date]), Dates[Year] = 2023)"),
            model.Calculate("[Total]", [DaxFilter.Of("Products[Price] > 10"), DaxFilter.Of(year, 2023), DaxFilter.Of("USERELATIONSHIP(Sales[ShipDate], Dates[Date])")]));
        Is("for a query", 1, model.Evaluate("EVALUATE VALUES(Products[Color])", [DaxFilter.Of(color, "Red")]).Rows);
        Is("selected", model.Calculate("[Total]", [DaxFilter.Of(color, "Red", "Blue")]),
            model.Cells([color], [["Red"]], ["CALCULATE([Total], ALLSELECTED(Products[Color]))"], [DaxFilter.Of(color, "Red", "Blue")])[0, 0]);
        Refused<DaxException>("no filter", () => model.Calculate("[Total]", [DaxFilter.Of("Products[Nothing] = 1")]));
        Refused<ArgumentException>("rows of another length", () => DaxFilter.Of([color, price], [["Red"]]));
    }

    /// <summary>Columns and tables that formulas give, in whatever order they need each other.</summary>
    void Calculated()
    {
        var model = new DataModel();
        var items = model.AddTable("Items");
        items.AddColumn("Key", ModelData.From(ModelType.WholeNumber, [1, 2, 3]));
        items.AddColumn("Price", ModelData.From(ModelType.DecimalNumber, [1.5, 2.0, 10.0]));
        var sales = model.AddTable("Sales");
        sales.AddColumn("Item", ModelData.From(ModelType.WholeNumber, [1, 1, 2, 4]));
        var pieces = sales.AddColumn("Pieces", ModelData.From(ModelType.WholeNumber, [10, 20, 5, 1]));
        model.Relate(sales["Item"]!, items["Key"]!);
        var amount = sales.AddColumn("Amount", "Sales[Pieces] * RELATED(Items[Price])");
        Is("a column of a formula", ("15; 30; 10; ", ModelType.DecimalNumber), (Values(amount), amount.Type));
        items.AddMeasure("Turnover", "SUM(Sales[Amount])");
        var sold = items.AddColumn("Sold", "[Turnover]");
        var share = items.AddColumn("Share", "DIVIDE([Sold], SUM(Items[Sold]))");
        Is("over a measure", "45; 10; ", Values(sold));
        Is("over the column before", "0.8181818181818182; 0.18181818181818182; ", Values(share));
        var good = model.AddTable("Good", "SELECTCOLUMNS(FILTER(Items, [Sold] > 20), \"Item\", Items[Key], \"Worth\", Items[Sold])");
        var count = sales.AddColumn("Good", "COUNTROWS(FILTER(Good, Good[Item] = Sales[Item])) + 0");
        Is("a table of a formula", ("1", "45"), (Values(good["Item"]!), Values(good["Worth"]!)));
        Is("over that table", "1; 1; 0; 0", Values(count));

        // Values change, and with them all that needs them; the order in which the columns stand does not matter.
        pieces.Data = ModelData.From(ModelType.WholeNumber, [10, 20, 50, 1]);
        Is("nothing wrong", 0, model.Recalculate().Count);
        Is("the first", "15; 30; 100; ", Values(amount));
        Is("the second", "45; 100; ", Values(sold));
        Is("the table", "1; 2", Values(good["Item"]!));
        Is("the last", "1; 1; 1; 0", Values(count));

        // What is wrong stays as it was, and says so; the others go on.
        amount.Formula = "Sales[Pieces] * RELATED(Items[Cost])";
        var wrong = model.Recalculate();
        Is("one is wrong", "Name in Sales[Amount]", string.Join("; ", wrong.Select(e => $"{e.Error} in {e.Object}")));
        Is("it keeps its values", "15; 30; 100; ", Values(amount));
        amount.Formula = "[Share] * 2 + RELATED(Items[Sold])";
        Is("a circle", true, model.Recalculate().Any(e => e.Error == DaxError.Circle));
        amount.Formula = "Sales[Pieces] * 2";
        Is("mended", 0, model.Recalculate().Count);
        Is("anew", "20; 40; 100; 2", Values(amount));
        Refused<DaxException>("a wrong column", () => sales.AddColumn("Wrong", "Sales[Nothing]"));
        Is("which is not there", null, sales["Wrong"]);
        Refused<DaxException>("a wrong table", () => model.AddTable("Wrong", "1 + 1"));
        Is("which is not there either", null, model["Wrong"]);
        Refused<InvalidOperationException>("a name twice", () => sales.AddColumn("Pieces", "1"));
    }

    static string Values(ModelColumn column) => string.Join("; ", Enumerable.Range(0, column.Data.Count).Select(row => column.Data[row].ToString()));

    /// <summary>What is calculated for many rows and cells at once is what each gives alone.</summary>
    void AtOnce(DataModel model)
    {
        // A variable that is read where its values are only just being calculated.
        Is("variables", "1-1a; 2-2a; 3-3a", string.Join("; ", Rows(model.Evaluate("""
            EVALUATE SELECTCOLUMNS(FILTER(Products, Products[ProductKey] <= 3), "x",
                VAR a = Products[ProductKey] & "a" VAR b = Products[ProductKey] & "-" RETURN COALESCE(b, "") & a)
            """)).Order(StringComparer.Ordinal)));
        Is("formulas put together by chance", (150, 0), new DaxMix(7).Run(150, model, Console.WriteLine) is var (asked, _, apart) ? (Math.Max(asked, 150), apart) : default);
    }

    /// <summary>A run ends when somebody says so, or when it goes too far.</summary>
    void Limits(DataModel model)
    {
        // Minutes of work: for each of 25,600 pairs of rows a sum over the sales left to see.
        const string Long = "SUMX(CROSSJOIN(SELECTCOLUMNS(Sales, \"a\", Sales[Qty]), SELECTCOLUMNS(Sales, \"b\", Sales[Qty])), "
            + "SUMX(CROSSJOIN(SELECTCOLUMNS(Sales, \"c\", Sales[Qty]), SELECTCOLUMNS(Sales, \"d\", Sales[Qty])), [a] + [b] * [c] - [d]))";
        using var soon = new CancellationTokenSource(100);
        Refused<OperationCanceledException>("ended by the caller", () => model.Calculate(Long, null, new DaxOptions { Cancellation = soon.Token }));
        try
        {
            model.Calculate(Long, null, new DaxOptions { MostRows = 10_000 });
            Is("too many rows", "refused", "done");
        }
        catch (DaxException e)
        {
            Is("too many rows", DaxError.Limit, e.Error);
        }
    }
}
