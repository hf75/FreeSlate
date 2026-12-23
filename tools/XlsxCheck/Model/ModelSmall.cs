using FreeSlate;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Storage;

namespace XlsxCheck.Model;

/// <summary>What `small` checks of data models without Excel: what is written is read again, and a change leaves alone what it does not concern.</summary>
sealed class ModelSmall : SmallSteps
{
    public override string Name => "model";

    public override void Run(string folder)
    {
        foreach (var name in ModelMade.Names.Where(n => n != "rows"))
            Round(name, Path.Combine(folder, name + ".xlsx"));
        Changes();
        KeyFigures();
        Names();
        Refusals();
        Parts(folder);
        Damage();
    }

    /// <summary>A model in a workbook that is saved says the same when it is read, and gives the very same part as long as nobody changes it.</summary>
    void Round(string name, string path)
    {
        using var made = ModelMade.Of(name);
        var facts = Facts(made.Model);
        made.Book.Save(path);
        using var book = Workbook.Open(path);
        var model = book.ReadModel()!;
        Is(name + " read again", "", Difference(facts, Facts(model)));
        Is(name + " unchanged", true, ReferenceEquals(ModelFile.Write(model), model.Stored!.Part));
        Is(name + " written into the workbook again", "", Written(book, model));
    }

    /// <summary>The names of a workbook's parts that are others after its model was written into it again.</summary>
    static string Written(Workbook book, DataModel model)
    {
        var before = book.Package.PartNames.ToDictionary(n => n, n => book.Package.ReadBytes(n));
        book.WriteModel(model);
        return string.Join(' ', book.Package.PartNames.Where(n => !before.TryGetValue(n, out var bytes) || !bytes.AsSpan().SequenceEqual(book.Package.ReadBytes(n))));
    }

    /// <summary>Which files of the database another word about a model changes. Files of values stay where it is not about values.</summary>
    void Changes()
    {
        byte[] star, levels;
        using (var made = ModelMade.Of("star"))
            star = ModelFile.Write(made.Model);
        using (var made = ModelMade.Of("levels"))
            levels = ModelFile.Write(made.Model);

        Change("a measure", star, "MdxScript.0.scr.xml", m => m["Sales"]!.AddMeasure("Pieces", "SUM(Sales[Count])").Format = "#,0");
        Change("a formula", star, "MdxScript.0.scr.xml", m => m.Measure("Revenue")!.Formula = "1");
        Change("a measure taken away", star, "MdxScript.0.scr.xml", m => m["Sales"]!.Remove(m.Measure("Revenue")!));
        Change("the format of a measure", star, "MdxScript.0.scr.xml", m => m.Measure("Revenue")!.Format = "0.0");
        Change("the format of a column", star, "Sales.1.dim.xml", m => m["Sales"]!["Price"]!.Format = "#,0.00");
        Change("a description", star, "Items.1.dim.xml", m => m["Items"]!.Description = "What there is");
        Change("a hidden table", star, "Model.0.cub.xml", m => m["Items"]!.Hidden = true);
        Change("a hidden column", star, "Items.1.dim.xml Model.0.cub.xml", m => m["Items"]!["Weight"]!.Hidden = true);
        Change("another name of a table", star, "Items.0.det.xml Items.1.dim.xml Items.1.prt.xml MdxScript.0.scr.xml Model.0.cub.xml", m => m["Items"]!.Name = "Goods");
        Change("another name of a column", star, "Items.1.dim.xml", m => m["Items"]!["Weight"]!.Name = "Kilograms");
        Change("a relationship that sleeps", star, "Sales.0.det.xml", m => m.Relationships[0].Active = false);
        Change("a relationship taken away", star, "Customers.0.det.xml Customers.0.tbl.xml Customers.1.dim.xml -R$Sales Sales.0.det.xml Sales.0.tbl.xml Sales.1.dim.xml", m => m.Remove(m.Relationships[1]));
        Change("other values", star, "+Sales.Count +H$Sales$Count Sales.0.det.xml Sales.0.tbl.xml Sales.1.dim.xml Sales.1.prt.xml", m => m["Sales"]!["Count"]!.Data = ModelData.From(ModelType.WholeNumber, Enumerable.Range(0, 7).Select(i => ModelValue.Of(i * 5L))));
        Change("the same values", star, "", m => m["Sales"]!["Count"]!.Data = ModelData.From(ModelType.WholeNumber, Enumerable.Range(0, 7).Select(i => m["Sales"]!["Count"]!.Data[i])));
        Change("a column more", star, "+Items.Colour +H$Items$Colour Items.0.det.xml Items.0.dim\\info.1.xml Items.0.tbl.xml Items.1.dim.xml Items.1.prt.xml Model.0.cub.xml Sales.0.det.xml",
            m => m["Items"]!.AddColumn("Colour", ModelData.From(ModelType.Text, Enumerable.Range(0, 5).Select(i => ModelValue.Of("c" + i)))));
        Change("a table taken away", star, "-Kinds", m => m.Remove(m["Dates"]!), partly: true);
        Change("a level less", levels, "+U$Days$Calendar Days.0.tbl.xml Days.1.dim.xml", m => m["Days"]!.Hierarchies[0].Levels.RemoveAt(2));
        Change("another order", levels, "+H$Days$Month +U$Days$Calendar +U$Days$Days_of_months Days.0.det.xml Days.0.tbl.xml Days.1.dim.xml Days.1.prt.xml", m => m["Days"]!["Month"]!.SortBy = null);
    }

    /// <summary>
    /// A key figure as Power Pivot writes it, with a statement of its own: it stays as long as it says what the model says. Its goal is a measure made
    /// for it, or one of the user's.
    /// </summary>
    void KeyFigures()
    {
        using var made = ModelMade.Of("goals");
        foreach (var goal in new[] { "_Revenue Goal", "Budget" })
        {
            var statement = $"CREATE KPI CURRENTCUBE.[Revenue] AS Measures.[Revenue], ASSOCIATED_MEASURE_GROUP = 'Sales', GOAL = Measures.[{goal}], STATUS = Measures.[_Revenue Status], STATUS_GRAPHIC = 'Three Traffic Lights Rimmed';";
            var part = Rewritten(ModelFile.Write(made.Model), "MdxScript", script =>
            {
                // The note this engine makes a key figure with goes, the statement comes; what is left of "_Revenue Goal" is a measure like others where the goal is another.
                var note = script.IndexOf("<Name>FreeSlate.KeyFigure</Name>", StringComparison.Ordinal);
                var end = script.LastIndexOf("</Text>", note, StringComparison.Ordinal);
                note = script.LastIndexOf("<Annotation>", note, StringComparison.Ordinal);
                var rest = script[(script.IndexOf("</Annotation>", note, StringComparison.Ordinal) + "</Annotation>".Length)..];
                return script[..end] + statement + "\n" + script[end..note] + rest;
            });
            var read = ModelFile.Read(part);
            var revenue = read.Measure("Revenue")!;
            Is($"a key figure with {goal}", $"{(goal[0] == '_' ? "100" : "[Budget]")} / IF([Revenue]<50,-1,IF([Revenue]<80,0,1)) /  / Three Traffic Lights Rimmed / {(goal[0] == '_' ? "0" : "")}",
                revenue.Kpi is { } kpi ? $"{kpi.Target} / {kpi.Status} / {kpi.Trend} / {kpi.StatusPicture} / {kpi.TargetFormat}" : null);
            Is($"a key figure with {goal}, unchanged", true, ReferenceEquals(ModelFile.Write(read), read.Stored!.Part));

            revenue.Formula = "0+" + revenue.Formula;
            revenue.Kpi!.Status = "1";
            Is($"a key figure with {goal} and another state", "the same, with its statement", Again(read, statement));
            revenue.Kpi.StatusPicture = "Five Bars Colored";
            Is($"a key figure with {goal} and another picture", "the same", Again(read, statement));
            revenue.Name = "Turnover";
            Is($"a key figure with {goal} and another name", "the same", Again(read, statement));
            revenue.Kpi = null;
            Is($"a key figure with {goal} no more", "the same", Again(read, statement));
        }

        // Names somebody has taken are left alone.
        var orders = made.Model.Measure("Orders")!;
        orders.Kpi!.Trend = "";
        made.Model["Sales"]!.AddMeasure("_Orders Goal", "1");
        made.Model["Sales"]!.AddMeasure("_Orders Trend", "2");
        Is("a key figure whose names are taken", "the same", Again(made.Model, "CREATE KPI"));

        // What comes of a model that is written and read again.
        static string Again(DataModel model, string statement)
        {
            var part = ModelFile.Write(model);
            var script = System.Text.Encoding.UTF8.GetString(Files(part).Single(f => f.Key.StartsWith("MdxScript", StringComparison.Ordinal)).Value.Bytes());
            return Difference(Facts(model), Facts(ModelFile.Read(part))) is { Length: > 0 } others ? others : "the same" + (script.Contains(statement, StringComparison.Ordinal) ? ", with its statement" : "");
        }
    }

    /// <summary>A part with another text in the file whose name begins so.</summary>
    static byte[] Rewritten(byte[] part, string file, Func<string, string> change)
    {
        var backup = Backup.Read(part);
        var groups = backup.Groups.Select(g => g with
        {
            Files = [.. g.Files.Select(f => f.Name.Split('\\')[^1].StartsWith(file, StringComparison.Ordinal)
                ? new BackupFile(f.Name, System.Text.Encoding.UTF8.GetBytes(change(System.Text.Encoding.UTF8.GetString(f.Bytes())))) : f)],
        }).ToList();
        return Backup.Write(groups, backup.DatabaseId, "Microsoft_SQLServer_AnalysisServices", backup.Language, new DateTime(2024, 1, 31));
    }

    /// <param name="files">
    /// The files that are to be others, in alphabetical order; +Sales.Count stands for all that belongs to the column, -R$Sales for files that are to go.
    /// </param>
    /// <param name="partly">Whether to look only at what the model says then.</param>
    void Change(string what, byte[] part, string files, Action<DataModel> change, bool partly = false)
    {
        var model = ModelFile.Read(part);
        change(model);
        var facts = Facts(model);
        var changed = ModelFile.Write(model);
        Is(what + " read again", "", Difference(facts, Facts(ModelFile.Read(changed))));
        if (partly)
            return;
        var wanted = files.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(f => f.Replace('_', ' ')).ToHashSet();
        var others = new SortedSet<string>(StringComparer.Ordinal);
        Dictionary<string, BackupFile> before = Files(part), after = Files(changed);
        foreach (var (name, file) in after)
        {
            if (!before.TryGetValue(name, out var was) || !was.Bytes().AsSpan().SequenceEqual(file.Bytes()))
                others.Add(Owner(name, '+'));
        }
        foreach (var name in before.Keys.Except(after.Keys))
        {
            if (!others.Contains(Owner(name, '+')))
                others.Add(Owner(name, '-'));
        }
        Is(what + ", files", string.Join(' ', wanted.Order(StringComparer.Ordinal)), string.Join(' ', others));

        // "0.Sales.Count.dictionary" belongs to Sales.Count, "0.H$Sales$Count.hidx" and "H$Sales$Count.0.tbl.xml" to H$Sales$Count.
        string Owner(string name, char sign)
        {
            if (name.Contains('\\'))
                return name;
            var own = char.IsAsciiDigit(name[0]) ? name[(name.IndexOf('.') + 1)..] : name;
            if (own[1] == '$')
                own = own[..own.IndexOf('.')] is var index && index.StartsWith("R$", StringComparison.Ordinal) ? index[..index.IndexOf('$', 2)] : own[..own.IndexOf('.')];
            else if (own.Length == name.Length)
                return name;
            else
                own = string.Join('.', own.Split('.')[..2]);
            return wanted.Contains(sign + own) || !wanted.Contains(name) ? sign + own : name;
        }
    }

    /// <summary>The files of a part by their names, those that every table has with their folders: "Sales.0.dim\info.1.xml".</summary>
    static Dictionary<string, BackupFile> Files(byte[] part)
    {
        return Backup.Read(part).Groups.SelectMany(g => g.Files).ToDictionary(f => Short(f.Name.Split('\\')));

        static string Short(string[] path) => path[^1].StartsWith("info.", StringComparison.Ordinal) ? path[^2] + '\\' + path[^1] : path[^1];
    }

    /// <summary>What the engine calls the columns of a table where their names mean something to it, and what it keeps of texts.</summary>
    void Names()
    {
        var model = new DataModel();
        var table = model.AddTable("T");
        foreach (var name in "Name Name_ Name__ Id_ ID key KEY_ Row Key2 Key2a LCID1033".Split(' '))
            table.AddColumn(name, ModelData.From(ModelType.Text, ["a ", "A", " b"]));
        var part = ModelFile.Write(model);
        var definition = DefinitionText.Read(Files(part)["T.1.dim.xml"]);
        var space = definition.Name.Namespace;
        Is("names of relations", "Name_ Name_1 Name__ Id_ ID_1 key_ KEY_1 Row Key2_ Key2a LCID1033_",
            string.Join(' ', definition.Descendants(space + "AttributeRelationship").Select(r => r.Element(space + "Name")!.Value)));

        Is("texts that are loaded", "a|a| b", Texts(table["Name"]!));
        table["Row"]!.Formula = "[Name]&\" \"";
        table["Row"]!.Data = ModelData.From(ModelType.Text, ["a ", "A ", "a"]);
        Is("texts that are calculated", "a |a |a", Texts(table["Row"]!));
        Is("texts that are calculated, read again", "a |a |a", Texts(ModelFile.Read(ModelFile.Write(model))["T"]!["Row"]!));

        static string Texts(ModelColumn column) => string.Join('|', Enumerable.Range(0, column.Data.Count).Select(i => column.Data[i].Text));
    }

    /// <summary>Models Excel would not take are not written.</summary>
    void Refusals()
    {
        using var made = ModelMade.Of("star");
        var model = made.Model;
        ModelTable sales = model["Sales"]!, items = model["Items"]!;
        var names = items["Name"]!.Data;
        items["Name"]!.Data = ModelData.From(ModelType.Text, "Pen pen Ink Tea Lamp".Split(' ').Select(ModelValue.Of));
        Refused<InvalidOperationException>("a key twice", () => ModelFile.Write(model));
        items["Name"]!.Data = ModelData.From(ModelType.Text, new[] { "Pen", "", "Ink", "Tea", "Lamp" }.Select(t => t.Length == 0 ? ModelValue.Blank : ModelValue.Of(t)));
        Refused<InvalidOperationException>("a blank among keys", () => ModelFile.Write(model));
        items["Name"]!.Data = names;
        items["Group"]!.Data = ModelData.From(ModelType.Text, [ModelValue.Of("Office")]);
        Refused<InvalidOperationException>("columns of different lengths", () => ModelFile.Write(model));
        items["Group"]!.Data = ModelData.From(ModelType.Text, "Office Office Food Food Home".Split(' ').Select(ModelValue.Of));
        items["Name"]!.SortBy = items["Weight"];
        items["Group"]!.SortBy = items["Weight"];
        Refused<InvalidOperationException>("an order with two keys for a value", () => ModelFile.Write(model));
        items["Group"]!.SortBy = null;
        items["Weight"]!.Formula = "LEN(Items[Name])";
        Refused<InvalidOperationException>("an order by what is calculated from the column", () => ModelFile.Write(model));
        items["Weight"]!.Formula = "[Pieces of all]";
        model["Dates"]!.AddMeasure("Pieces of all", "COUNTROWS(FILTER(Items,Items[Name]<>BLANK()))");
        Refused<InvalidOperationException>("an order by what a measure calculates from the column", () => ModelFile.Write(model));
        model["Dates"]!.Remove(model.Measure("Pieces of all")!);
        items["Weight"]!.Formula = "LEN(Items[Group])";
        Is("an order by what is calculated from another column", true, ModelFile.Write(model).Length > 0);
        items["Weight"]!.Formula = null;
        sales.DateColumn = sales["Date"];
        Refused<InvalidOperationException>("a day twice in a table of dates", () => ModelFile.Write(model));
        sales.DateColumn = null;
        Is("the model as it was", true, ModelFile.Write(model).Length > 0);
        Refused<InvalidOperationException>("a relationship of a table to itself", () => model.Relate(sales["Item"]!, sales["Item"]!));
        Refused<InvalidOperationException>("a table called Measures", () => model.AddTable("measures"));
    }

    /// <summary>What a workbook has besides the part of its model comes and goes with it.</summary>
    void Parts(string folder)
    {
        var path = Path.Combine(folder, "parts.xlsx");
        using (var made = ModelMade.Of("star"))
        {
            var model = made.Model;
            Is("connections", "WorksheetConnection_Sales WorksheetConnection_Items WorksheetConnection_Customers WorksheetConnection_Dates", string.Join(' ', model.Tables.Select(t => t.Connection)));
            Is("hidden names", "Sales[]", made.Book.Names["_xlcn.WorksheetConnection_Sales"]?.Text);
            model.Remove(model["Dates"]!);
            made.Book.WriteModel(model);
            Is("a connection gone with its table", false, Text(made.Book, "/xl/connections.xml").Contains("WorksheetConnection_Dates", StringComparison.Ordinal));
            Is("a name gone with its table", true, made.Book.Names["_xlcn.WorksheetConnection_Dates"] == null && made.Book.Names["_xlcn.WorksheetConnection_Items"] != null);
            made.Book.Save(path);
        }
        using var book = Workbook.Open(path);
        var read = book.ReadModel()!;
        Is("where tables come from", "Worksheet Sales Worksheet Items Worksheet Customers", string.Join(' ', read.Tables.Select(t => $"{t.SourceKind} {t.Source}")));
        book.WriteModel(null);
        Is("the model gone", true, book.ReadModel() == null && !book.Package.PartNames.Any(n => n.Contains("model", StringComparison.Ordinal) || n.Contains("connections", StringComparison.Ordinal)));
        Is("its names gone", 0, book.Names.Count());
        book.Save(path);
        using var plain = Workbook.Open(path);
        Is("its list gone", false, Text(plain, "/xl/workbook.xml").Contains("dataModel", StringComparison.Ordinal));

        static string Text(Workbook book, string part) => System.Text.Encoding.UTF8.GetString(book.Package.ReadBytes(part));
    }

    /// <summary>A damaged part is read as far as its damage does no harm, or refused; nothing else happens.</summary>
    void Damage()
    {
        byte[] part;
        using (var made = ModelMade.Of("star"))
            part = ModelFile.Write(made.Model);
        var random = new Random(1);
        var otherwise = "";
        for (var trial = 0; trial < 200 && otherwise.Length == 0; trial++)
        {
            var damaged = trial % 10 == 9 ? part[..random.Next(part.Length)] : (byte[])part.Clone();
            for (var i = 0; i < 1 + trial % 4 && damaged.Length > 0; i++)
                damaged[random.Next(damaged.Length)] = (byte)random.Next(256);
            try
            {
                Facts(ModelFile.Read(damaged));
            }
            catch (InvalidDataException)
            {
            }
            catch (Exception e)
            {
                otherwise = $"trial {trial}: {e.GetType().Name} {e.Message}";
            }
        }
        Is("damaged parts", "", otherwise);
    }

    static List<string> Facts(DataModel model) => [.. ModelFacts.Of(model), .. ModelUses.Of(model)];

    static string Difference(List<string> wanted, List<string> got) =>
        string.Join(" // ", wanted.Except(got).Take(2).Concat(got.Except(wanted).Take(2)).Select(l => l.Length > 160 ? l[..160] + "…" : l));
}
