using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;

namespace XlsxCheck.Model;

sealed partial class ModelExcel
{
    /// <summary>The measure Excel adds to a model it is given, and its formula.</summary>
    public const string Added = "Added by Excel";
    public static string Count(string table) => $"COUNTROWS('{table.Replace("'", "''", StringComparison.Ordinal)}')";

    /// <summary>
    /// Has Excel open a workbook the engine wrote, tell its model, add a measure, refresh the model and save the workbook; gives what it tells
    /// before and after.
    /// </summary>
    /// <param name="begin">Told what is to be done next, for a message about what failed.</param>
    public (List<string> Opened, List<string> Changed) Use(string path, string saveAs, DataModel model, Action<string> begin)
    {
        begin("opened");
        dynamic book = excel.Step(() => excel.Open(path));
        try
        {
            begin("asked");
            List<string> opened = Told();
            begin("changed");
            string[] measure = [model.Tables[0].Name, Added, Count(model.Tables[0].Name), "whole:true"];
            excel.Step(() => { AddMeasure(book, measure); return 0; });
            begin("refreshed");
            excel.Step(() => { book.Model.Refresh(); return 0; });
            excel.WaitReady();
            List<string> changed = Told();
            begin("saved");
            excel.Step(() => { book.SaveAs(Filename: saveAs, FileFormat: OpenXmlWorkbook, AddToMru: false); return 0; });
            begin("read again");
            return (opened, changed);

            List<string> Told()
            {
                List<string> facts = Facts(book);
                facts.AddRange((List<string>)Uses(book, model));
                return facts;
            }
        }
        finally
        {
            if (!excel.Broken)
                ExcelSession.Close(book);
        }
    }

    /// <summary>What Excel's engine answers by the indexes of a model that is open, in the lines of <see cref="ModelUses"/>.</summary>
    /// <param name="model">The model as this engine knows it, for the names.</param>
    public List<string> Uses(dynamic book, DataModel model)
    {
        var connection = excel.Step<object>(() => book.Model.DataModelConnection.ModelConnection.ADOConnection);
        var facts = new List<string>();
        foreach (var table in model.Tables)
        {
            foreach (var column in table.Columns)
            {
                if (ModelUses.IsAsked(column))
                    facts.Add(ModelUses.Order(column.ToString(), Members(connection, $"{Name(table.Name)}.{Name(column.Name)}.{Name(column.Name)}", column.Type)));
            }
            foreach (var hierarchy in table.Hierarchies)
            {
                foreach (var (name, column) in hierarchy.Levels)
                    facts.Add(ModelUses.Level(hierarchy.ToString(), name, Members(connection, $"{Name(table.Name)}.{Name(hierarchy.Name)}.{Name(name)}", column.Type)));
            }
        }
        foreach (var relationship in model.Relationships)
        {
            if (!ModelUses.IsAsked(relationship.To))
                continue;
            string from = Column(relationship.From), to = Column(relationship.To);
            var count = $"COUNTROWS({Table(relationship.From)})" + (relationship.Active ? "" : $",USERELATIONSHIP({from},{to})");
            var (_, rows) = excel.Step(() => Rows(connection, $"EVALUATE ADDCOLUMNS(VALUES({to}),\"n\",CALCULATE({count}))"));
            facts.Add(ModelUses.Related(relationship.ToString(), rows.Where(r => r[1] != null).Select(r => $"{Text(r[0], relationship.To.Type)}: {Convert.ToInt64(r[1], Plain)}")));
        }
        return facts;

        static string Name(string name) => $"[{name.Replace("]", "]]", StringComparison.Ordinal)}]";
        static string Table(ModelColumn of) => $"'{of.Table.Name.Replace("'", "''", StringComparison.Ordinal)}'";
        static string Column(ModelColumn column) => Table(column) + Name(column.Name);
    }

    /// <summary>The members of a level in MDX, the language field lists and pivot tables ask in: they stand in the order the file keeps.</summary>
    List<string> Members(object connection, string level, ModelType type)
    {
        var (names, rows) = excel.Step(() => Rows(connection, $"SELECT {{[Measures].DefaultMember}} ON 0, {level}.ALLMEMBERS DIMENSION PROPERTIES MEMBER_KEY ON 1 FROM [Model]"));
        var key = names.FindLastIndex(n => n.EndsWith("[MEMBER_KEY]", StringComparison.Ordinal));
        if (key < 0)
            throw new InvalidOperationException("Members come without keys: " + string.Join(' ', names));
        return [.. rows.Select(r => Key(r[key] as string, type))];
    }

    /// <summary>A key comes as a text in American notation: "2.5", "1/31/2024 1:30:00 PM", "True".</summary>
    static string Key(string? key, ModelType type) => key == null ? "~" : type switch
    {
        ModelType.WholeNumber => key,
        ModelType.DecimalNumber => ModelFacts.Text(double.Parse(key, Plain)),
        ModelType.Currency => ModelFacts.Text(decimal.Parse(key, Plain)),
        ModelType.Date => ModelFacts.Text(DateTime.Parse(key, Plain)),
        ModelType.TrueFalse => key == "True" ? "true" : "false",
        _ => ModelFacts.Text(key),
    };

    static string Text(object? value, ModelType type) => type switch
    {
        ModelType.Date when value is double days => ModelFacts.Text(DateTime.FromOADate(days)),
        _ => Text(value, type == ModelType.Currency ? 6 : 0),
    };
}
