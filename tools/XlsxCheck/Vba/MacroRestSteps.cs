using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Smaller things of old macros: modules made as sheets, workbooks of one sheet that is no worksheet, the records of a set the program gives, and tables of a database in the data model. What is wanted was measured
/// with macros in Excel, the records with a set made in memory, the tables with a database for its provider; the questions about modules are in questions/vba/macrorest (08).
/// </summary>
public sealed class MacroRestSteps : SmallSteps
{
    public override string Name => "macro-rest";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Modules, Kinds, Records, Outside })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    /// <summary>Records in memory with the members those of ADO have.</summary>
    sealed class Set(object?[][] records) : VbaObject
    {
        static readonly VbaType Described = VbaType.Of<Set>("Recordset", t =>
        {
            t.Get("EOF As Boolean", o => o.At >= o.records.Length);
            t.Get("Fields As Object", o => new Fields(o));
            t.Method("MoveNext", o => o.At++);
            t.Method("MoveFirst", o => o.At = 0);
        });

        readonly object?[][] records = records;

        public int At { get; private set; }

        public object? Value(int field) => records[At][field];

        public int Width => records[0].Length;

        public override VbaType Type => Described;
    }

    sealed class Fields(Set set) : VbaObject
    {
        static readonly VbaType Described = VbaType.Of<Fields>("Fields", t =>
        {
            t.Get("Count As Long", o => o.set.Width);
            t.Get("Item(Index) As Object", (o, a) => new Field(o.set, a[0].ToInt32()));
            t.Default("Item");
        });

        readonly Set set = set;

        public override VbaType Type => Described;
    }

    sealed class Field(Set set, int index) : VbaObject
    {
        static readonly VbaType Described = VbaType.Of<Field>("Field", t =>
        {
            t.Get("Value", o => o.set.Value(o.index) switch
            {
                null => VbaValue.Null,
                string text => text,
                DateTime date => date,
                bool flag => flag,
                double number => number,
                _ => throw new VbaException(13),
            });
            t.Default("Value");
        });

        readonly Set set = set;
        readonly int index = index;

        public override VbaType Type => Described;
    }

    static VbaValue Run(ExcelApplication excel, Workbook book, string code, params VbaValue[] arguments)
    {
        (book.Macros ?? book.AddMacros()).Add(VbaModuleKind.Standard, "Steps", code.ReplaceLineEndings("\r\n"));
        return excel.RunAsync("Steps.Ask", arguments).AsTask().GetAwaiter().GetResult();
    }

    void Outside()
    {
        var excel = new ExcelApplication(new Quiet());
        var book = Workbook.Create("Data");
        excel.Open(book);
        book.Connections.Sources.Add(new Queries.ModelSourceSteps.Shop());
        Is("tables of a database", "shop 1 True 2 \"Goods\",\"Orders\" 6 OLEDB;Provider=Shop.1;Data Source=shop.db False|Orders Goods|Goods 3 shop|Orders 3 shop|5 5 1004 1 2|\"Orders\" Orders 1 0|0 0", Run(excel, book, """"""
            Function Ask()
                Dim c As WorkbookConnection, t As ModelTable, r As ModelRelationship, n As Long
                Const Way = "OLEDB;Provider=Shop.1;Data Source=shop.db"
                Set c = ActiveWorkbook.Connections.Add2("shop", "The shop", Way, """Goods"",""Orders""", xlCmdTableCollection, True, True)
                Ask = c.Name & " " & c.Type & " " & c.InModel & " " & c.ModelTables.Count & " " & c.OLEDBConnection.CommandText & " " & c.OLEDBConnection.CommandType & " " & c.OLEDBConnection.Connection & " " & c.OLEDBConnection.RefreshOnFileOpen
                For Each r In ActiveWorkbook.Model.ModelRelationships
                    Ask = Ask & "|" & r.ForeignKeyTable.Name & " " & r.PrimaryKeyTable.Name
                Next
                For Each t In ActiveWorkbook.Model.ModelTables
                    Ask = Ask & "|" & t.SourceName & " " & t.RecordCount & " " & t.SourceWorkbookConnection.Name
                Next
                On Error Resume Next
                ActiveWorkbook.Connections.Add2 "odbc", "", "ODBC;DSN=x", "SELECT 1", xlCmdSql, True, False
                Ask = Ask & "|" & Err.Number: Err.Clear
                ActiveWorkbook.Connections.Add2 "any", "", Way, "Goods", xlCmdDefault, True, False
                Ask = Ask & " " & Err.Number: Err.Clear
                ActiveWorkbook.Connections.Add2 "none", "", Way, "Nothing", xlCmdTable, True, False
                Ask = Ask & " " & Err.Number & " " & (Err.Description Like "*'Nothing' was not found*") * -1 & " " & ActiveWorkbook.Connections.Count: Err.Clear
                On Error GoTo 0
                c.OLEDBConnection.CommandText = """Orders"""
                c.Refresh
                Ask = Ask & "|" & c.OLEDBConnection.CommandText & " " & ActiveWorkbook.Model.ModelTables(1).Name & " " & c.ModelTables.Count & " " & ActiveWorkbook.Model.ModelRelationships.Count
                c.Delete
                Ask = Ask & "|" & ActiveWorkbook.Model.ModelTables.Count & " " & ActiveWorkbook.Connections.Count
            End Function
            """""").ToText());
        book = Workbook.Create("Data");
        excel.Open(book);
        book.Connections.Sources.Add(new Queries.ModelSourceSteps.Shop());
        Is("a connection of its own for the model, and a query as the recorder writes it", "plain 0|plain1 1 Goods|Query - Sales 1 Sales 2 It|4", Run(excel, book, """"""
            Function Ask()
                Dim c As WorkbookConnection, m As WorkbookConnection
                Const Way = "OLEDB;Provider=Shop.1;Data Source=shop.db"
                Set c = ActiveWorkbook.Connections.Add2("plain", "", Way, "Goods", xlCmdTable, False, False)
                Set m = ActiveWorkbook.Model.AddConnection(c)
                Ask = c.Name & " " & c.ModelTables.Count & "|" & m.Name & " " & m.ModelTables.Count & " " & m.ModelTables(1).Name
                ActiveWorkbook.Queries.Add "Sales", "#table(type table [A = number], {{1}, {2}})"
                ActiveWorkbook.Connections.Add2 "Query - Sales", "It", "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales;Extended Properties=""""", """Sales""", 6, True, False
                Set c = ActiveWorkbook.Connections("Query - Sales")
                Ask = Ask & "|" & c.Name & " " & c.ModelTables.Count & " " & c.ModelTables(1).Name & " " & c.ModelTables(1).RecordCount & " " & c.Description & "|" & ActiveWorkbook.Connections.Count
            End Function
            """""").ToText());
    }

    void Modules()
    {
        var excel = new ExcelApplication(new Quiet());
        var book = Workbook.Create("Data");
        excel.Open(book);
        Is("a module as a sheet", "Module Module1 1 1 Module3 3", Run(excel, book, """
            Function Ask()
                Dim m As Object
                Set m = Modules.Add
                Ask = TypeName(m) & " " & m.Name & " " & m.Index & " " & Modules.Count
                Set m = ActiveWorkbook.Modules.Add(Count:=2)
                Ask = Ask & " " & m.Name & " " & Modules.Count
                Modules("Module2").Delete
                Modules(1).Name = "First"
            End Function
            """).ToText());
        Is("the modules of the project", "ThisWorkbook Sheet1 Steps First Module3", string.Join(" ", book.Macros!.Modules.Select(m => m.Name)));
        Is("they are kept", "ThisWorkbook Sheet1 Steps First Module3", string.Join(" ", Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)).Macros!.Modules.Select(m => m.Name)));
    }

    void Kinds()
    {
        var excel = new ExcelApplication(new Quiet());
        var book = Workbook.Create("Data");
        excel.Open(book);
        Is("workbooks of one sheet", "Chart1 Chart 1 0|Macro1 3 1 1 Macro1|Macro1 4 1 1 Macro2|Dialog 1004", Run(excel, book, """
            Function Ask()
                Dim b As Object
                Set b = Workbooks.Add(-4109)
                Ask = b.Sheets(1).Name & " " & TypeName(b.Sheets(1)) & " " & b.Sheets.Count & " " & b.Worksheets.Count
                Set b = Workbooks.Add(3)
                Ask = Ask & "|" & b.Sheets(1).Name & " " & b.Sheets(1).Type & " " & b.Sheets.Count & " " & b.Excel4MacroSheets.Count
                Ask = Ask & " " & b.Name
                Set b = Workbooks.Add(4)
                Ask = Ask & "|" & b.Sheets(1).Name & " " & b.Sheets(1).Type & " " & b.Excel4MacroSheets.Count & " " & b.Excel4IntlMacroSheets.Count & " " & b.Name
                On Error Resume Next
                Set b = Workbooks.Add(-4116)
                Ask = Ask & "|Dialog " & Err.Number
            End Function
            """).ToText());
        var made = excel.Workbooks[^1];
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary })
        {
            var again = Workbook.Open(made.ToArray(format));
            Is("the international kind is kept, " + format, "Macro1 Macro 4", $"{again.Sheets[0].Name} {again.Sheets[0].Kind} {TypeOf(again)}");
        }

        static string TypeOf(Workbook book)
        {
            var excel = new ExcelApplication(new Quiet());
            excel.Open(book);
            return excel.Object.Call("ActiveSheet").AsObject!.Call("Type").ToText();
        }
    }

    void Records()
    {
        var excel = new ExcelApplication(new Quiet());
        var book = Workbook.Create("Data");
        var sheet = book.ActiveSheet;
        excel.Open(book);
        sheet["A2"] = "old";
        sheet["C3"] = "old";
        sheet.SetNumberFormat("B2", "0.000");
        sheet.SetNumberFormat("C2", "0.000");
        book.History.Begin();
        var set = new Set(
        [
            ["plain", 1.5, new DateTime(2020, 1, 1, 12, 0, 0), true],
            ["=1+1", 3d, null, false],
            ["'x", 4.5, new DateTime(2020, 1, 3), true],
            ["", 6d, new DateTime(2020, 1, 4), false],
        ]);
        Is("the records", "4 True 0", Run(excel, book, """
            Function Ask(r)
                Ask = Range("A2").CopyFromRecordset(r) & " " & r.EOF & " " & Range("G1").CopyFromRecordset(r)
                r.MoveFirst
                r.MoveNext
                Range("G2").CopyFromRecordset r, 2, 2
                On Error Resume Next
                Range("K1").CopyFromRecordset r, -1
                Range("L1").Value = Err.Number
                Err.Clear
                Range("K1").CopyFromRecordset Nothing
                Range("M1").Value = Err.Number <> 0
            End Function
            """, set).ToText());
        Is("texts stay", "plain|=1+1|x|", string.Join("|", Enumerable.Range(1, 4).Select(r => sheet[r, 0].ToString())));
        Is("no formula, the apostrophe is a mark", "False False True", $"{sheet.HasFormula(2, 0)} {sheet.Style(2, 0).QuotePrefix} {sheet.Style(3, 0).QuotePrefix}");
        Is("numbers keep the format, dates get theirs", "1.5 0.000 43831.5 m/d/yyyy True", string.Create(System.Globalization.CultureInfo.InvariantCulture,
            $"{sheet[1, 1].Number} {sheet.Style(1, 1).NumberFormatCode} {sheet[1, 2].Number} {sheet.Style(1, 2).NumberFormatCode} {sheet[2, 2].IsEmpty}"));
        Is("some of them", "=1+1 3 x 4.5 True True", string.Create(System.Globalization.CultureInfo.InvariantCulture,
            $"{sheet[1, 6]} {sheet[1, 7].Number} {sheet[2, 6]} {sheet[2, 7].Number} {sheet[1, 8].IsEmpty} {sheet[3, 6].IsEmpty}"));
        Is("what is refused", "-2147467259 TRUE 2", string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{sheet["L1"].Number} {sheet["M1"]} {set.At - 1}"));
        book.History.Undo();
        Is("undone", "old 0.000", $"{sheet["A2"]} {sheet.Style(1, 2).NumberFormatCode}");
    }

    sealed class Quiet : IExcelHost;
}
