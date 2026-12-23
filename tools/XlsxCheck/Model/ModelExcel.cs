using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;

namespace XlsxCheck.Model;

/// <summary>
/// Excel's side of the checks of data models: makes a workbook as a script says, and tells what the engine behind its model answers (in the
/// lines of <see cref="ModelFacts"/>), asked over the connection the object model gives.
/// </summary>
[SupportedOSPlatform("windows")]
sealed partial class ModelExcel(ExcelSession excel)
{
    // XlCmdType, XlFileFormat
    const int CommandExcel = 7, CommandTableCollection = 6, OpenXmlWorkbook = 51;

    /// <summary>How many rows are fetched at once.</summary>
    const int Chunk = 20_000;

    static readonly CultureInfo Plain = CultureInfo.InvariantCulture;

    /// <summary>A failure of a step or a question that says what went wrong and leaves Excel usable.</summary>
    public static bool IsFailure(Exception e) =>
        e is COMException or IOException or InvalidOperationException or FormatException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or ArgumentException or System.Reflection.TargetInvocationException;

    public static string Reason(Exception e) => (e.InnerException ?? e).Message.ReplaceLineEndings(" ");

    /// <summary>Makes the workbook of a script and saves it.</summary>
    public void Make(ModelScript script, string empty)
    {
        Directory.CreateDirectory(ModelScript.Artifacts);
        dynamic? book = null;
        try
        {
            if (script.Steps is [{ Word: "open" } open, ..])
                book = excel.Step(() => excel.Open(Repo.File(open.Rest)));
            else
                book = excel.Step(() => excel.Open(empty));
            foreach (var step in script.Steps)
                excel.Step(() => { Do(book, step); return 0; });
            excel.Step(() => { book.SaveAs(Filename: script.Workbook, FileFormat: OpenXmlWorkbook, AddToMru: false); return 0; });
        }
        finally
        {
            if (book != null && !excel.Broken)
                ExcelSession.Close(book);
        }
    }

    void Do(dynamic book, ModelStep step)
    {
        switch (step.Word)
        {
            case "open":
                break;
            case "table":
                AddTable(book, step.Rest, step.Lines);
                break;
            case "tomodel":
                book.Connections.Add2("WorksheetConnection_" + step.Rest, "", "WORKSHEET;" + book.FullName, book.Name + "!" + step.Rest, CommandExcel, true, false);
                break;
            case "query":
                book.Queries.Add(step.Rest, string.Join('\n', step.Lines));
                break;
            case "load":
                book.Connections.Add2("Query - " + step.Rest, "", $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={step.Rest};Extended Properties=\"\"",
                    $"\"{step.Rest}\"", CommandTableCollection, true, false);
                break;
            case "relate":
            {
                var parts = step.Rest.Split('|');
                dynamic relationship = book.Model.ModelRelationships.Add(Column(book, parts[0]), Column(book, parts[1]));
                if (parts.Length > 2 && parts[2] == "inactive")
                    relationship.Active = false;
                break;
            }
            case "measure":
                AddMeasure(book, step.Rest.Split('|'));
                break;
            case "pivot":
                Summarize(book, step.Rest.Split('|'));
                break;
            case "group":
                Group(book, step.Rest);
                break;
            default:
                throw new FormatException("What is " + step.Word + "?");
        }
    }

    /// <summary>Puts a column of the model into the values of a pivot table, the only one of the workbook: Excel adds a measure to the model for it.</summary>
    static void Summarize(dynamic book, string[] parts)
    {
        var pivot = Pivot(book);
        var bracket = parts[0].IndexOf('[', StringComparison.Ordinal);
        // XlConsolidationFunction
        var function = parts[1] switch
        {
            "sum" => -4157, "count" => -4112, "average" => -4106, "max" => -4136, "min" => -4139, "stdev" => -4155, "stdevp" => -4156, "var" => -4164, "varp" => -4165, "distinct" => 11,
            _ => throw new FormatException("What is " + parts[1] + "?"),
        };
        dynamic field = pivot.CubeFields.GetMeasure($"[{parts[0][..bracket]}].{parts[0][bracket..]}", function, parts[2]);
        pivot.AddDataField(field, parts[2]);
    }

    /// <summary>Has the pivot table group a column of dates: Excel adds columns to the model that calculate year, quarter and month of each.</summary>
    static void Group(dynamic book, string column)
    {
        const int rows = 1; // XlPivotFieldOrientation
        var pivot = Pivot(book);
        var bracket = column.IndexOf('[', StringComparison.Ordinal);
        pivot.CubeFields[$"[{column[..bracket]}].{column[bracket..]}"].AutoGroup(rows, 1);
    }

    static dynamic Pivot(dynamic book)
    {
        const int external = 2, version = 6; // XlPivotTableSourceType, XlPivotTableVersionList
        dynamic sheet = book.Worksheets[book.Worksheets.Count]; // the sheets of tables stand before the one the workbook began with
        if ((int)sheet.PivotTables().Count == 0)
            book.PivotCaches().Create(external, book.Connections["ThisWorkbookDataModel"], version).CreatePivotTable(sheet.Cells[3, 1], "Pivot", true, version);
        return sheet.PivotTables(1);
    }

    static void AddTable(dynamic book, string name, List<string> lines)
    {
        var rows = lines.Select(l => l.Split('\t')).ToArray();
        var width = rows.Max(r => r.Length);
        var values = new object?[rows.Length, width];
        for (var row = 0; row < rows.Length; row++)
        {
            for (var column = 0; column < rows[row].Length; column++)
                values[row, column] = row == 0 ? rows[row][column] : Cell(rows[row][column]);
        }
        dynamic sheet = book.Worksheets.Add();
        dynamic range = sheet.Range[sheet.Cells[1, 1], sheet.Cells[rows.Length, width]];
        range.Value = values;
        sheet.ListObjects.Add(1, range, Type.Missing, 1).Name = name;
    }

    static object? Cell(string text) => text switch
    {
        "" => null,
        "true" => true,
        "false" => false,
        ['\'', .. var rest] => rest,
        ['d', .. var date] when DateTime.TryParse(date, Plain, DateTimeStyles.None, out var time) => time,
        _ => double.Parse(text, Plain),
    };

    internal static dynamic Table(dynamic book, string name)
    {
        foreach (var table in book.Model.ModelTables)
        {
            if ((string)table.Name == name)
                return table;
        }
        throw new InvalidOperationException("The model has no table " + name);
    }

    internal static dynamic Column(dynamic book, string name)
    {
        var bracket = name.IndexOf('[', StringComparison.Ordinal);
        foreach (var column in Table(book, name[..bracket]).ModelTableColumns)
        {
            if ((string)column.Name == name[(bracket + 1)..^1])
                return column;
        }
        throw new InvalidOperationException("The model has no column " + name);
    }

    /// <summary>
    /// A formula in DAX as the object model takes it: in the notation of the user's settings, also from calls in English ("," there would be a decimal sign).
    /// </summary>
    internal static string Local(dynamic book, string formula)
    {
        const int listSeparator = 5; // XlApplicationInternational
        if ((string)book.Application.International[listSeparator] != ";")
            return formula;
        var result = new StringBuilder(formula.Length);
        var quoted = '\0';
        foreach (var c in formula)
        {
            if (quoted != '\0')
                quoted = c == quoted ? '\0' : quoted;
            else if (c is '"' or '\'' or '[')
                quoted = c == '[' ? ']' : c;
            result.Append(quoted != '\0' ? c : c switch { ',' => ';', '.' => ',', _ => c });
        }
        return result.ToString();
    }

    /// <summary>table|name|formula|format|description; the formula in English notation.</summary>
    internal static void AddMeasure(dynamic book, string[] parts)
    {
        var format = (parts.Length > 3 ? parts[3] : "").Split(':');
        dynamic model = book.Model;
        object look = format[0] switch
        {
            "whole" => model.ModelFormatWholeNumber[bool.Parse(format[1])],
            "decimal" => model.ModelFormatDecimalNumber[bool.Parse(format[1]), int.Parse(format[2], Plain)],
            "percent" => model.ModelFormatPercentageNumber[bool.Parse(format[1]), int.Parse(format[2], Plain)],
            "currency" => model.ModelFormatCurrency[format[1], int.Parse(format[2], Plain)],
            "scientific" => model.ModelFormatScientificNumber[int.Parse(format[1], Plain)],
            "date" => model.ModelFormatDate[string.Join(':', format[1..])],
            "logical" => model.ModelFormatBoolean,
            _ => model.ModelFormatGeneral,
        };
        ExcelSession.Call((object)model.ModelMeasures, "Add",
            [("MeasureName", parts[1]), ("AssociatedTable", (object)Table(book, parts[0])), ("Formula", Local(book, parts[2])), ("FormatInformation", look), ("Description", parts.Length > 4 ? parts[4] : "")]);
    }

    /// <summary>What Excel says about the model of a workbook it opens, optionally after something was done to it.</summary>
    public List<string> Ask(string path, Action<dynamic>? before = null, string? saveAs = null)
    {
        dynamic book = excel.Step(() => excel.Open(path));
        try
        {
            if (before != null)
                excel.Step(() => { before(book); return 0; });
            var facts = Facts(book);
            if (saveAs != null)
                excel.Step(() => { book.SaveAs(Filename: saveAs, FileFormat: OpenXmlWorkbook, AddToMru: false); return 0; });
            return facts;
        }
        finally
        {
            if (!excel.Broken)
                ExcelSession.Close(book);
        }
    }

    public List<string> Facts(dynamic book)
    {
        var connection = excel.Step<object>(() => book.Model.DataModelConnection.ModelConnection.ADOConnection);
        var description = excel.Step(() => (string)Rows(connection, "SELECT * FROM SYSTEMRESTRICTSCHEMA($SYSTEM.DISCOVER_CSDL_METADATA, [CATALOG_NAME]='Microsoft_SQLServer_AnalysisServices', [VERSION]='1.1')").Rows[0][0]!);
        var formulas = excel.Step(() => Formulas(connection));
        var indicators = excel.Step(() => Kpis(connection));
        var unseen = excel.Step(() => Unseen(connection));
        var tables = ModelDescription.Read(XElement.Parse(description), formulas, indicators, unseen, out var relationships);
        var facts = new List<string>();
        var rows = new List<string>();
        foreach (var table in tables)
        {
            var values = excel.Step(() => Values(connection, table.Name, table.Columns, out table.Rows));
            facts.AddRange(table.Facts());
            rows.AddRange(values.Facts());
        }
        return [.. facts, .. relationships, .. rows];
    }

    /// <summary>The formulas of measures and calculated columns by table and name.</summary>
    static Dictionary<(string, string), string> Formulas(object connection)
    {
        var formulas = new Dictionary<(string, string), string>();
        var (names, rows) = Rows(connection, "SELECT * FROM $SYSTEM.MDSCHEMA_MEASURES");
        int table = names.IndexOf("MEASUREGROUP_NAME"), name = names.IndexOf("MEASURE_NAME"), formula = names.IndexOf("EXPRESSION");
        foreach (object?[] row in rows)
        {
            if (row[table] is string t && row[formula] is string f)
                formulas[(t, (string)row[name]!)] = f;
        }
        (names, rows) = Rows(connection, "SELECT * FROM $SYSTEM.DISCOVER_CALC_DEPENDENCY WHERE [OBJECT_TYPE] = 'CALC_COLUMN'");
        (table, name, formula) = (names.IndexOf("TABLE"), names.IndexOf("OBJECT"), names.IndexOf("EXPRESSION"));
        foreach (object?[] row in rows)
            formulas[((string)row[table]!, (string)row[name]!)] = (string)row[formula]!;
        return formulas;
    }

    static List<string> Kpis(object connection)
    {
        var result = new List<string>();
        var (names, rows) = Rows(connection, "SELECT * FROM $SYSTEM.MDSCHEMA_KPIS");
        foreach (object?[] row in rows)
            result.Add(string.Join('\t', ((string[])["MEASUREGROUP_NAME", "KPI_NAME", "KPI_GOAL", "KPI_STATUS", "KPI_TREND", "KPI_STATUS_GRAPHIC", "KPI_TREND_GRAPHIC"]).Select(n => row[names.IndexOf(n)] as string ?? "")));
        return result;
    }

    /// <summary>The hierarchies nobody sees, as "[Days].[Calendar]": the description of the model does not say that of them.</summary>
    static HashSet<string> Unseen(object connection)
    {
        var (names, rows) = Rows(connection, "SELECT * FROM $SYSTEM.MDSCHEMA_HIERARCHIES");
        int cube = names.IndexOf("CUBE_NAME"), name = names.IndexOf("HIERARCHY_UNIQUE_NAME"), visible = names.IndexOf("HIERARCHY_IS_VISIBLE");
        return [.. rows.Where(r => r[cube] as string == "Model" && r[visible] is false).Select(r => (string)r[name]!)];
    }

    /// <summary>All values of a table, asked in chunks.</summary>
    static ModelRows Values(object connection, string table, List<string> columns, out int count)
    {
        var rows = new ModelRows(table, [.. columns]);
        count = 0;
        if (columns.Count == 0)
            return rows;
        dynamic answer = ((dynamic)connection).Execute($"EVALUATE '{table.Replace("'", "''", StringComparison.Ordinal)}'");
        try
        {
            // The answer names its columns Sales[Order].
            var places = columns.Select(c => Enumerable.Range(0, (int)answer.Fields.Count).First(i => (string)answer.Fields[i].Name == $"{table}[{c}]")).ToArray();
            var types = places.Select(p => (int)answer.Fields[p].Type).ToArray();
            var cells = new string[places.Length];
            while (!(bool)answer.EOF)
            {
                var chunk = (object?[,])answer.GetRows(Chunk);
                for (var row = 0; row < chunk.GetLength(1); row++, count++)
                {
                    for (var i = 0; i < cells.Length; i++)
                        cells[i] = Text(chunk[places[i], row], types[i]);
                    rows.Add(cells);
                }
            }
        }
        finally
        {
            answer.Close();
        }
        return rows;
    }

    /// <summary>A value in the notation of the facts; ADO gives whole numbers and money both as decimals and tells them apart by the column's type (6: money).</summary>
    static string Text(object? value, int type) => value switch
    {
        null or DBNull => "~",
        string text => ModelFacts.Text(text),
        bool logical => logical ? "true" : "false",
        decimal number => type == 6 ? ModelFacts.Text(number) : number.ToString("0", Plain),
        double number => ModelFacts.Text(number),
        DateTime time => ModelFacts.Text(time),
        byte[] bytes => "x" + Convert.ToHexString(bytes),
        _ => Convert.ToString(value, Plain) ?? "",
    };

    static (List<string> Names, List<object?[]> Rows) Rows(object connection, string query)
    {
        try
        {
            dynamic answer = ((dynamic)connection).Execute(query);
            var names = new List<string>();
            for (var i = 0; i < (int)answer.Fields.Count; i++)
                names.Add((string)answer.Fields[i].Name);
            var rows = new List<object?[]>();
            if (!(bool)answer.EOF)
            {
                var values = (object?[,])answer.GetRows();
                for (var row = 0; row < values.GetLength(1); row++)
                    rows.Add([.. Enumerable.Range(0, names.Count).Select(i => values[i, row] is DBNull ? null : values[i, row])]);
            }
            answer.Close();
            return (names, rows);
        }
        catch (COMException e) when ((uint)e.HResult >> 28 == 0xC) // the engine's own errors, not those of the way to it
        {
            throw new InvalidOperationException($"{e.Message} ({(query.Length > 200 ? query[..200] : query)})");
        }
    }
}
