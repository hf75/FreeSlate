using System.Globalization;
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
    /// <param name="model">What the model in the workbook is.</param>
    /// <param name="refreshed">What it is to be when it has been refreshed.</param>
    /// <param name="begin">Told what is to be done next, for a message about what failed.</param>
    public (List<string> Opened, List<string> Changed) Use(string path, string saveAs, DataModel model, DataModel refreshed, Action<string> begin)
    {
        begin("opened");
        dynamic book = excel.Step(() => excel.Open(path));
        try
        {
            begin("asked");
            List<string> opened = Told(model);
            begin("changed");
            string[] measure = [model.Tables[0].Name, Added, Count(model.Tables[0].Name), "whole:true"];
            excel.Step(() => { AddMeasure(book, measure); return 0; });
            begin("refreshed");
            Dictionary<string, DateTime> before = Filled(book);
            excel.Step(() => { book.Model.Refresh(); return 0; });
            excel.WaitReady();
            Dictionary<string, DateTime> after = Filled(book);
            if (model.Tables.FirstOrDefault(t => t.SourceKind is ModelSourceKind.Worksheet or ModelSourceKind.Query && after[t.Name] <= before[t.Name]) is { } left)
                throw new InvalidOperationException($"Excel gave the table {left.Name} no rows.");
            List<string> changed = Told(refreshed);
            begin("saved");
            excel.Step(() => { book.SaveAs(Filename: saveAs, FileFormat: OpenXmlWorkbook, AddToMru: false); return 0; });
            begin("read again");
            return (opened, changed);

            List<string> Told(DataModel of)
            {
                List<string> facts = Facts(book);
                facts.AddRange((List<string>)Uses(book, of));
                return facts;
            }
        }
        finally
        {
            if (!excel.Broken)
                ExcelSession.Close(book);
        }
    }

    /// <summary>When each table last got its rows. Excel says nothing where a refresh fails; only this stays as it was then.</summary>
    Dictionary<string, DateTime> Filled(dynamic book)
    {
        var connection = excel.Step<object>(() => book.Model.DataModelConnection.ModelConnection.ADOConnection);
        var (_, rows) = excel.Step(() => Rows(connection, "SELECT [CUBE_NAME],[LAST_DATA_UPDATE] FROM $SYSTEM.MDSCHEMA_CUBES WHERE [CUBE_SOURCE]=2"));
        return rows.ToDictionary(r => ((string)r[0]!)[1..], r => (DateTime)r[1]!);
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
                    facts.Add(ModelUses.Order(column, Members(connection, $"{Name(table.Name)}.{Name(column.Name)}.{Name(column.Name)}", column.Type)));
            }
            foreach (var hierarchy in table.Hierarchies)
            {
                foreach (var (name, column) in hierarchy.Levels)
                    facts.Add(ModelUses.Level(hierarchy.ToString(), name, Members(connection, $"{Name(table.Name)}.{Name(hierarchy.Name)}.{Name(name)}", column.Type).Select(ModelUses.Member)));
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
    List<ModelValue> Members(object connection, string level, ModelType type)
    {
        var (names, rows) = excel.Step(() => Rows(connection, $"SELECT {{[Measures].DefaultMember}} ON 0, {level}.ALLMEMBERS DIMENSION PROPERTIES MEMBER_KEY ON 1 FROM [Model]"));
        var key = names.FindLastIndex(n => n.EndsWith("[MEMBER_KEY]", StringComparison.Ordinal));
        if (key < 0 && rows.Count == 0)
            return [];
        if (key < 0)
            throw new InvalidOperationException("Members come without keys: " + string.Join(' ', names));
        return [.. rows.Select(r => Key(r[key] as string, type))];
    }

    /// <summary>A key comes as a text in American notation: "2.5", "1/31/2024 1:30:00 PM", "True".</summary>
    static ModelValue Key(string? key, ModelType type) => key == null ? ModelValue.Blank : type switch
    {
        ModelType.WholeNumber => ModelValue.Of(long.Parse(key, Plain)),
        ModelType.DecimalNumber => ModelValue.Of(key switch
        {
            "inf" => double.PositiveInfinity,
            "-inf" => double.NegativeInfinity,
            _ => key.Contains("nan", StringComparison.Ordinal) ? double.NaN : double.Parse(key, Plain),
        }),
        ModelType.Currency => ModelValue.OfMoney(decimal.ToOACurrency(decimal.Parse(key, Plain))),
        ModelType.Date => ModelValue.OfDate(Time(key).ToOADate()),
        ModelType.TrueFalse => ModelValue.Of(key == "True"),
        _ => ModelValue.Of(key),
    };

    /// <summary>A date with its time; of the first day of all only the time is told: "12:00:00 PM".</summary>
    static DateTime Time(string key)
    {
        var time = DateTime.Parse(key, Plain, DateTimeStyles.NoCurrentDateDefault);
        return time.Year == 1 ? DateTime.FromOADate(0) + time.TimeOfDay : time;
    }

    static string Text(object? value, ModelType type) => type switch
    {
        ModelType.Date when value is double days => ModelFacts.Text(DateTime.FromOADate(days)),
        _ => Text(value, type == ModelType.Currency ? 6 : 0),
    };
}
