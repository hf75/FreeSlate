using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Model;

/// <summary>A workbook the engine makes with a data model in it, for Excel to open: each has one thing more than others, so that a refusal tells which.</summary>
sealed class ModelMade : IDisposable
{
    static readonly CultureInfo Plain = CultureInfo.InvariantCulture;

    static readonly (string Name, Action<ModelMade> Fill)[] All =
    [
        ("table", m => m.Sales()),
        ("star", m => m.Star()),
        ("chain", m => m.Chain()),
        ("looks", m => m.Looks()),
        ("levels", m => m.Levels()),
        ("goals", m => m.Goals()),
        ("formulas", m => m.Formulas()),
        ("calendar", m => m.Calendar()),
        ("loose", m => m.Loose()),
        ("nothing", m => m.Nothing()),
        ("english", m => m.English()),
        ("pivot", m => m.Pivot()),
        ("texts", m => m.Texts()),
        ("words", m => m.Words()),
        ("long", m => m.Long()),
        ("rows", m => m.Rows()),
        ("wide", m => m.Wide()),
    ];

    public static IEnumerable<string> Names => All.Select(a => a.Name);

    ModelMade(string name, Workbook? book = null, DataModel? model = null) => (Name, Book, Model) = (name, book ?? Workbook.Create("Start"), model ?? new DataModel { Language = 1031 });

    public string Name { get; }
    public Workbook Book { get; }
    public DataModel Model { get; }

    /// <summary>Makes one of the workbooks and puts its model into it.</summary>
    public static ModelMade Of(string name)
    {
        var made = new ModelMade(name);
        All.First(a => a.Name == name).Fill(made);
        made.Book.WriteModel(made.Model);
        return made;
    }

    /// <summary>The workbook of a script with more in the model Excel made: a table, relationships, orders, levels, calculated columns, a key figure.</summary>
    public static ModelMade More(string name, Workbook book)
    {
        var made = new ModelMade(name, book, book.ReadModel()!);
        if (name == "star")
            made.MoreOfStar();
        else
            made.MoreOfQueries();
        book.WriteModel(made.Model);
        return made;
    }

    public void Dispose() => Book.Dispose();

    /// <summary>A new model that says what another says.</summary>
    /// <param name="without">Whether to leave out the last row of tables that come from somewhere: whoever asks there finds it again.</param>
    public static DataModel Copy(DataModel of, bool without = false)
    {
        var copy = new DataModel { Language = of.Language };
        var columns = new Dictionary<ModelColumn, ModelColumn>();
        foreach (var table in of.Tables)
        {
            var other = copy.AddTable(table.Name);
            (other.Description, other.Hidden, other.Formula, other.SourceKind, other.Connection, other.Source) = (table.Description, table.Hidden, table.Formula, table.SourceKind, table.Connection, table.Source);
            var rows = table.Rows - (without && table.SourceKind != ModelSourceKind.None && table.Rows > 0 ? 1 : 0);
            foreach (var column in table.Columns)
            {
                var data = ModelData.From(column.Type, Enumerable.Range(0, rows).Select(row => column.Data[row]));
                var added = other.AddColumn(column.Name, data);
                (added.Formula, added.Format, added.Description, added.Hidden, added.Category, added.Source) = (column.Formula, column.Format, column.Description, column.Hidden, column.Category, column.Source);
                if (added.Formula != null)
                    added.Data = data; // what a formula gives is kept as it is, blanks at the end of texts too
                columns.Add(column, added);
            }
            foreach (var column in table.Columns.Where(c => c.SortBy != null))
                columns[column].SortBy = columns[column.SortBy!];
            other.DateColumn = table.DateColumn == null ? null : columns[table.DateColumn];
            foreach (var measure in table.Measures)
            {
                var added = other.AddMeasure(measure.Name, measure.Formula);
                (added.Format, added.Description, added.Hidden, added.Kpi, added.Implicit) = (measure.Format, measure.Description, measure.Hidden, measure.Kpi, measure.Implicit);
            }
            foreach (var hierarchy in table.Hierarchies)
            {
                var added = other.AddHierarchy(hierarchy.Name);
                (added.Description, added.Hidden) = (hierarchy.Description, hierarchy.Hidden);
                added.Levels.AddRange(hierarchy.Levels.Select(l => new ModelLevel(l.Name, columns[l.Column])));
            }
        }
        foreach (var relationship in of.Relationships)
            copy.Relate(columns[relationship.From], columns[relationship.To], relationship.Active);
        return copy;
    }

    /// <summary>
    /// The model as Excel sees it, which does not know the key figures this engine writes: measures nobody sees tell goal, state and trend. Nor does
    /// it know the formula of a table.
    /// </summary>
    public static DataModel SeenByExcel(DataModel of)
    {
        if (of.Measures.All(m => m.Kpi == null) && of.Tables.All(t => t.Formula == null))
            return of;
        var copy = Copy(of);
        foreach (var table in copy.Tables)
            table.Formula = null;
        foreach (var measure in copy.Measures.Where(m => m.Kpi != null).ToList())
        {
            var kpi = measure.Kpi!;
            foreach (var (part, formula, format) in ((string, string, string)[])[("Goal", kpi.Target, kpi.TargetFormat), ("Status", kpi.Status, ""), ("Trend", kpi.Trend, "")])
            {
                if (formula.Length == 0)
                    continue;
                var helper = measure.Table.AddMeasure($"_{measure.Name} {part}", formula);
                (helper.Hidden, helper.Format) = (true, format);
            }
            measure.Kpi = null;
        }
        return copy;
    }

    /// <summary>A table of the model, with its rows on a sheet too unless it comes from nowhere: 'text, d2024-01-31, true, $1.5, x00FF, numbers.</summary>
    ModelTable Table(string name, string headers, string[] rows, bool loose = false)
    {
        var titles = headers.Split(' ');
        var cells = rows.Select(r => r.Split(' ')).ToArray();
        var table = Model.AddTable(name);
        for (var i = 0; i < titles.Length; i++)
        {
            var texts = cells.Select(c => i < c.Length ? c[i] : "").ToArray();
            var type = TypeOf(texts);
            table.AddColumn(titles[i], ModelData.From(type, texts.Select(t => Value(t, type))));
        }
        if (loose)
            return table;
        table.SourceKind = ModelSourceKind.Worksheet;
        table.Source = name;
        var sheet = Book.AddSheet(name[..Math.Min(name.Length, 31)]);
        for (var i = 0; i < titles.Length; i++)
        {
            sheet[0, i] = titles[i];
            for (var row = 0; row < rows.Length; row++)
            {
                var value = table.Columns[i].Data[row];
                if (value.IsBlank)
                    continue;
                sheet[row + 1, i] = value.Type switch { ModelType.Text => value.Text, ModelType.TrueFalse => value.Logical, _ => value.Number };
            }
            if (table.Columns[i].Type == ModelType.Date)
                sheet.Format(new RangeRef(1, i, rows.Length, i), new FormatChange { NumberFormat = "yyyy-mm-dd" });
        }
        sheet.AddTable(new RangeRef(0, 0, rows.Length, titles.Length - 1), name);
        return table;
    }

    static ModelType TypeOf(string[] texts) => texts.FirstOrDefault(t => t.Length > 0) switch
    {
        null or ['\'', ..] => ModelType.Text,
        ['d', ..] => ModelType.Date,
        ['$', ..] => ModelType.Currency,
        ['x', ..] => ModelType.Binary,
        "true" or "false" => ModelType.TrueFalse,
        _ => texts.Any(t => t.Contains('.') || t.Contains('E')) ? ModelType.DecimalNumber : ModelType.WholeNumber,
    };

    static ModelValue Value(string text, ModelType type) => text.Length == 0 ? ModelValue.Blank : type switch
    {
        ModelType.Text => ModelValue.Of(text[1..].Replace('_', ' ')),
        ModelType.Date => ModelValue.OfDate(DateTime.Parse(text[1..], Plain).ToOADate()),
        ModelType.Currency => ModelValue.OfMoney((long)(decimal.Parse(text[1..], Plain) * 10000)),
        ModelType.Binary => ModelValue.Of(Convert.FromHexString(text[1..])),
        ModelType.TrueFalse => ModelValue.Of(text == "true"),
        ModelType.DecimalNumber => ModelValue.Of(double.Parse(text, Plain)),
        _ => ModelValue.Of(long.Parse(text, Plain)),
    };

    ModelTable Sales() => Table("Sales", "Order Item Customer Date Shipped Count Price Paid",
    [
        "1 'Pen 1 d2023-12-30 d2024-01-02 3 1.5 true", "2 'Ink 2 d2024-01-01 d2024-01-01 1 4.25 false", "3 'pen 1 d2024-01-01 d2024-01-03 2 1.5 true",
        "4 'Tea 9 d2024-01-02 d2024-01-03 7 2 ", "5 'Rice  d2024-01-03 d2024-01-03 1 0.99 true", "6 '_ 3 d2024-01-03 d2024-01-04 0 -3.5 false",
        "7 'Ink 2 d2024-01-04 d2024-01-04 12 4.25 true",
    ]);

    void Star()
    {
        var sales = Sales();
        var items = Table("Items", "Name Group Weight", ["'Pen 'Office 0.01", "'Ink 'Office 0.2", "'Tea 'Food 0.1", "'Rice 'Food 1", "'Lamp 'Home 2.5"]);
        var customers = Table("Customers", "Key Name City", ["1 'Ann 'Köln", "2 'Bob 'Oslo", "3 'Cid 'Köln", "4 'Dora 'Örebro"]);
        var dates = Table("Dates", "Date Year Day", [.. Enumerable.Range(0, 8).Select(i => new DateTime(2023, 12, 30).AddDays(i)).Select(d => $"d{d:yyyy-MM-dd} {d.Year} {d.Day}")]);
        Model.Relate(sales["Item"]!, items["Name"]!);
        Model.Relate(sales["Customer"]!, customers["Key"]!);
        Model.Relate(sales["Date"]!, dates["Date"]!);
        Model.Relate(sales["Shipped"]!, dates["Date"]!, active: false);
        var revenue = sales.AddMeasure("Revenue", "SUMX(Sales,Sales[Count]*Sales[Price])");
        revenue.Format = "#,0.00";
        revenue.Description = "What came in; \"all\" of it <gross> & more";
        sales.AddMeasure("Shipped later", "CALCULATE([Revenue],USERELATIONSHIP(Sales[Shipped],Dates[Date]))").Format = "#,0.00 %;-#,0.00 %;#,0.00 %";
        customers.AddMeasure("Who bought", "DISTINCTCOUNT(Sales[Customer])").Hidden = true;
        items.AddMeasure("It's 100 % [of] a;b", "1").Format = "0";
    }

    void MoreOfStar()
    {
        ModelTable sales = Model["Sales"]!, customers = Model["Customers"]!, products = Model["Products"]!, dates = Model["Dates"]!;
        var countries = Table("Countries", "Country Language", ["'France 'fr", "'Germany 'de", "'Norway 'no"]);
        Model.Relate(customers["Country"]!, countries["Country"]!);
        Model.Relate(sales["Shipped"]!, dates["Date"]!, active: false);
        Model.Relationships.First(r => r.To == products["Code"]).Active = false;
        sales.AddMeasure("Shipped later", "CALCULATE([Revenue],USERELATIONSHIP(Sales[Shipped],Dates[Date]))");
        Model.Measure("Orders")!.Kpi = new ModelKpi { Target = "200", Status = "IF([Orders]>200,1,-1)", StatusPicture = "Traffic Light - Single" };
        Computed(sales, "Amount", "Sales[Quantity]*Sales[Price]", ModelType.DecimalNumber, row => ModelValue.Of(sales["Quantity"]!.Data[row].Whole * sales["Price"]!.Data[row].Number));
        sales["Price"]!.Format = "#,0.00";
        products["Name"]!.SortBy = products["Code"];
        dates["Month"]!.SortBy = dates["MonthNo"];
        dates.DateColumn = dates["Date"];
        dates.AddHierarchy("Calendar", dates["Year"]!, dates["Month"]!, dates["Date"]!);
        customers.Description = "Who buys";
        customers["City"]!.Category = "City";
        customers["Key"]!.Hidden = true;
    }

    void MoreOfQueries()
    {
        ModelTable facts = Model["Sales facts"]!, items = Model["Items"]!, groups = Model["Groups"]!;
        Computed(facts, "Twice", "'Sales facts'[Count]*2", ModelType.WholeNumber, row => ModelValue.Of(facts["Count"]!.Data[row].Whole * 2));
        facts.AddMeasure("Twice as many", "SUM('Sales facts'[Twice])");
        items["Name"]!.SortBy = items["Weight"];
        items.AddHierarchy("Goods", items["Group"]!, items["Name"]!);
        var chiefs = Table("Chiefs", "Chief Age", ["'Ann 41", "'Bob 52"]);
        Model.Relate(groups["Chief"]!, chiefs["Chief"]!);
    }

    void Chain()
    {
        var orders = Table("Orders", "No Item Instead", ["1 'a 'b", "2 'b 'b", "3 'a 'c", "4 'd "]);
        var items = Table("Items", "Item Group", ["'a 'g", "'b 'h", "'c 'g"]);
        var groups = Table("Groups", "Group Kind", ["'g 1", "'h 2"]);
        var kinds = Table("Kinds", "Kind Name", ["1 'small", "2 'big"]);
        Model.Relate(orders["Item"]!, items["Item"]!);
        Model.Relate(items["Group"]!, groups["Group"]!);
        Model.Relate(groups["Kind"]!, kinds["Kind"]!);
        Model.Relate(orders["Instead"]!, items["Item"]!, active: false);
        orders.AddMeasure("Orders in all", "COUNTROWS(Orders)");
    }

    void Looks()
    {
        var places = Table("Places", "No Month City Site Where Secret When Money Flag",
            ["2 'February 'Köln 'http://a.example/1 'here 1 d2024-02-01 1.5 true", "1 'January 'Oslo 'http://a.example/2 'there 2 d2024-01-01 2.5 false", "3 'March 'Rom 'http://a.example/3 'there 3 d2024-03-01 -1 true"]);
        places.Description = "Where things are";
        places["Month"]!.SortBy = places["No"];
        places["City"]!.Category = "City";
        places["City"]!.Description = "In the language of the land";
        places["Site"]!.Category = "WebUrl";
        places["Where"]!.Category = "Place";
        places["Secret"]!.Hidden = true;
        places["Secret"]!.Format = "0";
        places["When"]!.Format = "Short Date";
        places["Money"]!.Format = "#,0.00 \"€\";-#,0.00 \"€\";#,0.00 \"€\"";
        places["Flag"]!.Format = "\"TRUE\";\"TRUE\";\"FALSE\"";
        Table("Hidden", "A", ["1", "2"]).Hidden = true;
    }

    void Levels()
    {
        var days = Table("Days", "Date Year Month MonthNo Day",
            [.. Enumerable.Range(0, 200).Select(i => new DateTime(2023, 9, 5).AddDays(i * 3)).Select(d => $"d{d:yyyy-MM-dd} {d.Year} '{d.ToString("MMMM", Plain)} {d.Month} {d.Day}")]);
        days["Month"]!.SortBy = days["MonthNo"];
        var calendar = days.AddHierarchy("Calendar", days["Year"]!, days["Month"]!, days["Date"]!);
        calendar.Description = "From years to days";
        days.AddHierarchy("Only days", days["Date"]!);
        days.AddHierarchy("Days of months", days["Day"]!, days["Month"]!).Hidden = true;
        var gaps = Table("Gaps", "A B", ["'x 1", "'x ", " 1", " 2", "'y 2"]);
        var named = gaps.AddHierarchy("Named", gaps["A"]!);
        named.Levels.Add(new ModelLevel("Second level", gaps["B"]!));
    }

    void Goals()
    {
        var sales = Sales();
        var revenue = sales.AddMeasure("Revenue", "SUMX(Sales,Sales[Count]*Sales[Price])");
        revenue.Format = "#,0.00";
        revenue.Kpi = new ModelKpi { Target = "100", Status = "IF([Revenue]<50,-1,IF([Revenue]<80,0,1))", StatusPicture = "Three Traffic Lights Rimmed", TargetFormat = "0" };
        sales.AddMeasure("Budget", "20");
        var orders = sales.AddMeasure("Orders", "COUNTROWS(Sales)");
        orders.Kpi = new ModelKpi { Target = "[Budget]", Status = "IF([Orders]>=[Budget],1,-1)", StatusPicture = "Traffic Light - Single", Trend = "0", TrendPicture = "Standard Arrow" };
    }

    void Formulas()
    {
        var sales = Sales();
        Computed(sales, "Amount", "Sales[Count]*Sales[Price]", ModelType.DecimalNumber, row => ModelValue.Of(sales["Count"]!.Data[row].Number * sales["Price"]!.Data[row].Number));
        Computed(sales, "Upper", "UPPER(Sales[Item])", ModelType.Text, row => sales["Item"]!.Data[row] is { IsBlank: false } item ? ModelValue.Of(item.Text.ToUpperInvariant()) : ModelValue.Blank);
        Computed(sales, "Big", "IF(Sales[Count]>2,Sales[Count])", ModelType.WholeNumber, row => sales["Count"]!.Data[row] is { Whole: > 2 } count ? count : ModelValue.Blank);
        Computed(sales, "Late", "Sales[Shipped]>Sales[Date]", ModelType.TrueFalse, row => ModelValue.Of(sales["Shipped"]!.Data[row].Number > sales["Date"]!.Data[row].Number));
        Computed(sales, "Next", "Sales[Date]+1", ModelType.Date, row => ModelValue.OfDate(sales["Date"]!.Data[row].Number + 1));
        // Calculated columns may be what a relationship goes by, and what another is sorted by, only not one they are calculated of: Excel's engine
        // takes that for a circle and answers nothing about such a model.
        var items = Table("Items", "Name Group", ["'ink 'Office", "'pen 'Office", "'tea 'Food"]);
        Computed(items, "Key", "UPPER(Items[Name])", ModelType.Text, row => ModelValue.Of(items["Name"]!.Data[row].Text.ToUpperInvariant()));
        Computed(items, "Place", "SWITCH(Items[Name],\"tea\",1,\"pen\",2,3)", ModelType.WholeNumber, row => ModelValue.Of(items["Name"]!.Data[row].Text switch { "tea" => 1L, "pen" => 2, _ => 3 }));
        items["Key"]!.SortBy = items["Place"];
        items["Place"]!.Hidden = true;
        Model.Relate(sales["Upper"]!, items["Key"]!);
        Table("Many", "Item Count", ["'Tea 7", "'Ink 12"], loose: true).Formula = "SELECTCOLUMNS(FILTER(Sales,Sales[Count]>5),\"Item\",Sales[Item],\"Count\",Sales[Count])";
    }

    /// <summary>A calculated column with its values, so that the calculation of this engine has no part in what is checked.</summary>
    static void Computed(ModelTable table, string name, string formula, ModelType type, Func<int, ModelValue> value)
    {
        var column = table.AddColumn(name, ModelData.From(type, Enumerable.Repeat(ModelValue.Blank, table.Rows)));
        column.Formula = formula;
        column.Data = ModelData.From(type, Enumerable.Range(0, table.Rows).Select(value));
    }

    void Calendar()
    {
        var dates = Table("Dates", "Date Year MonthNo", [.. Enumerable.Range(0, 60).Select(i => new DateTime(2024, 1, 1).AddDays(i)).Select(d => $"d{d:yyyy-MM-dd} {d.Year} {d.Month}")]);
        dates.DateColumn = dates["Date"];
        // Without a relationship only a table of dates loses the filter on its other columns.
        dates.AddMeasure("Days", "CALCULATE(CALCULATE(COUNTROWS(Dates),DATESYTD(Dates[Date])),Dates[MonthNo]=2)");
    }

    void Loose() => Table("Loose", "Text Whole Real Money When Flag Bytes",
    [
        "'a 1 0.5 $1.25 d1899-12-31 true x00", "'A -1 1E300 $-0.0001 d1900-02-28 false xFF00FF", " 9223372036854775807 -1E-300 $922337203685477.5807 d2024-02-29T13:14:15 true x",
        "'Ä     false ", "'_ -9223372036854775807 0 $0 d9999-12-31  x0102030405060708090A0B0C0D0E0F",
    ], loose: true);

    void Nothing()
    {
        Table("Nothing", "A B", []);
        var empty = Table("Empty", "Text Whole", ["", "", ""], loose: true);
        empty.AddColumn("Real", ModelData.From(ModelType.DecimalNumber, Enumerable.Repeat(ModelValue.Blank, 3)));
        empty.AddColumn("When", ModelData.From(ModelType.Date, Enumerable.Repeat(ModelValue.Blank, 3)));
        var none = Model.AddTable("None");
        none.AddColumn("Whole", ModelData.Empty(ModelType.WholeNumber));
        none.AddColumn("Text", ModelData.Empty(ModelType.Text));
        none.AddMeasure("Rows", "COUNTROWS(None)");
    }

    /// <summary>Columns Excel refuses to take from a sheet, for what their names mean, and one whose other name is taken. Calculated texts keep blanks at their end.</summary>
    void Words()
    {
        var words = Table("Words", "Key0 Key2 LCID1033 Member_Key Catalog_Name Cube_Name Is_PlaceholderMember Name Name_", ["1 2 3 4 5 6 7 'a 'b", "2 3 4 5 6 7 8 'c 'd"]);
        Computed(words, "Key3", "Words[Name]&\" \"", ModelType.Text, row => ModelValue.Of(words["Name"]!.Data[row].Text + " "));
    }

    /// <summary>Names as long as Excel takes them, of tables that begin alike too, whose rows are counted by measures with shorter names.</summary>
    void Long()
    {
        string Name(char first, int length) => string.Concat(Enumerable.Range(0, length).Select(i => (char)('a' + (first - 'a' + i) % 26)));
        ModelTable sales = Table(Name('a', 90), $"Key {Name('b', 100)}", ["1 2", "2 3", "2 5"]), items = Table(Name('c', 100), $"Key {Name('d', 100)}", ["1 'a", "2 'b"]);
        foreach (var length in (int[])[89, 100, 99])
            Table(Name('a', length), "Whole", ["1", "2", "3"], loose: true);
        Model.Relate(sales["Key"]!, items["Key"]!);
        items.AddHierarchy(Name('e', 100)).Levels.AddRange([new ModelLevel(Name('f', 100), items[Name('d', 100)]!), new ModelLevel("Key", items["Key"]!)]);
        sales.AddMeasure(Name('g', 255), $"SUM('{sales.Name}'[{Name('b', 100)}])");
        sales.AddMeasure(Name('h', 247), $"[{Name('g', 255)}]*2").Kpi = new ModelKpi { Target = "20", Status = $"IF([{Name('g', 255)}]>5,1,-1)", StatusPicture = "Traffic Light - Single" };
    }

    void English()
    {
        Model.Language = 1033;
        Star();
    }

    void Pivot()
    {
        var sales = Sales();
        foreach (var measure in new[] { sales.AddMeasure("Sum of Count", "SUM('Sales'[Count])"), sales.AddMeasure("Distinct Count of Item", "DISTINCTCOUNT('Sales'[Item])") })
            measure.Implicit = true;
        sales.AddMeasure("Best", "MAX(Sales[Price])");
    }

    void Texts()
    {
        // More than a page of texts, one longer than a page, and letters of every kind.
        var table = Model.AddTable("Texts");
        var texts = new List<string> { "Ä", "a", "B", "ß", "ss", "ø", "Ж", "漢字", "😀", "é", "e\u0301", "co-op", "coop", "\u00a0", "tab\there", "line\nbreak", new('x', 32_000), new('y', 600_000) };
        for (var i = 0; i < 2500; i++)
            texts.Add(string.Create(Plain, $"{i * 7919 % 10007} {new string((char)('a' + i % 26), 200)}"));
        table.AddColumn("Text", ModelData.From(ModelType.Text, texts.Select(ModelValue.Of)));
        table.AddColumn("No", ModelData.From(ModelType.WholeNumber, texts.Select((_, i) => ModelValue.Of((long)i))));
    }

    void Rows()
    {
        // Two segments of rows; runs of all lengths, packed numbers of many widths, a relationship over them.
        const int count = 1_300_000;
        var table = Model.AddTable("Rows");
        table.AddColumn("No", ModelData.From(ModelType.WholeNumber, Values(i => ModelValue.Of((long)i))));
        table.AddColumn("Runs", ModelData.From(ModelType.WholeNumber, Values(i => ModelValue.Of((long)(i / 1000 % 7)))));
        table.AddColumn("Mixed", ModelData.From(ModelType.DecimalNumber, Values(i => i % 100_000 < 60_000 ? ModelValue.Of(0.5) : ModelValue.Of(i * 7919L % 5000 / 4.0))));
        table.AddColumn("Few", ModelData.From(ModelType.Text, Values(i => i * 31L % 11 is 10 ? ModelValue.Blank : ModelValue.Of("k" + (i * 31L % 11).ToString(Plain)))));
        var keys = Model.AddTable("Keys");
        keys.AddColumn("Key", ModelData.From(ModelType.Text, Enumerable.Range(0, 9).Select(i => ModelValue.Of("K" + i.ToString(Plain)))));
        Model.Relate(table["Few"]!, keys["Key"]!);

        static IEnumerable<ModelValue> Values(Func<int, ModelValue> value) => Enumerable.Range(0, count).Select(value);
    }

    void Wide()
    {
        var table = Model.AddTable("Wide");
        for (var i = 0; i < 300; i++)
            table.AddColumn($"Column {i}", ModelData.From(ModelType.WholeNumber, Enumerable.Range(0, 5).Select(row => ModelValue.Of((long)(row * i)))));
    }
}
