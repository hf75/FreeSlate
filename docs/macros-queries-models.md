# Macros, queries, data models

Workbooks hold more than cells: macros in VBA with their dialogs, queries in Power Query's language M, a data model with
measures in DAX. The engine reads and writes all three, and runs them itself, without Excel. This guide goes on where
[Working with workbooks](workbooks.md) ends. The samples belong together.

None of it reaches anything outside the workbook by itself. Files, addresses, databases, messages, programs and printers
go through interfaces your program answers (`IVbaHost`, `IExcelHost`, `IConnectionSource`, `ICubeProvider`,
`IPythonRunner`); what it does not answer is refused.

- [Macros](#macros)
- [Events](#events)
- [Dialogs](#dialogs)
- [Building an editor for macros](#building-an-editor-for-macros)
- [Queries](#queries)
- [Files, addresses, databases](#files-addresses-databases)
- [Live values and Python](#live-values-and-python)
- [The language M alone](#the-language-m-alone)
- [Data models](#data-models)
- [DAX](#dax)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Macros

`book.Macros` is the workbook's VBA project: modules with the code the editor shows, dialogs with their controls,
references, protection and signatures. `AddMacros` begins one. The module behind a sheet goes along when the sheet is
copied or deleted, and what nobody changes is saved byte for byte.

```csharp
using FreeSlate;
using FreeSlate.Mashup;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Queries;

using var book = Workbook.Create("Data", "Report");
var data = book.Sheet("Data")!;
var macros = book.AddMacros();
macros.Add(VbaModuleKind.Standard, "Lists", """
    Sub Report()
        Range("A1:B4").Value = [{"Town","Sum";"Ulm",3;"Bonn",7;"Kiel",5}]
        ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:B4"), , xlYes).Range.AutoFilter Field:=2, Criteria1:=">4"
        Range("B2:B4").FormatConditions.Add(xlCellValue, xlGreater, "=6").Font.Bold = True
    End Sub

    Function Tax(ByVal amount As Double) As Double
        Tax = amount * 0.19
    End Function
    """);
macros.Run("Report");                                   // changes the workbook it belongs to
Console.WriteLine($"{data.Tables.Count()} table, row 2 hidden: {data.IsRowHidden(1)}");   // 1 table, row 2 hidden: True
Console.WriteLine(macros.Run("Tax", 200).ToText());     // 38
```

Macros see Excel's objects: ranges, formats, tables, filters, shapes, charts, diagrams, pivot tables, queries, windows and
the page setup. A member that is not there raises error 445 and names itself. A run is one step of the workbook's history, once that
has begun (`book.History.Begin()`).

SmartArt diagrams are changed as in Excel, point by point. `SmartArtLayouts`, `SmartArtColors` and `SmartArtQuickStyles` have
Excel's order and ids, so that a macro gets the layout it asks for by either; what draws it, and what `Name` tells, is
our own.

```csharp
macros.Add(VbaModuleKind.Standard, "Diagrams", """
    Function Steps() As String
        With ActiveSheet.Shapes.AddSmartArt(Application.SmartArtLayouts(39), 320, 10, 300, 120).SmartArt
            .AllNodes(1).TextFrame2.TextRange.Text = "Order"
            .AllNodes(2).TextFrame2.TextRange.Text = "by mail"
            .AllNodes(2).Demote
            .AllNodes(1).AddNode(msoSmartArtNodeAfter).TextFrame2.TextRange.Text = "Pack"
            .Color = Application.SmartArtColors(4)
            Steps = .AllNodes.Count & " points, " & .Nodes.Count & " of them steps, the second: " & .Nodes(2).TextFrame2.TextRange.Text
        End With
    End Function
    """);
Console.WriteLine(macros.Run("Steps").ToText());        // 4 points, 3 of them steps, the second: Pack
```

Macro sheets of Excel 4 run as well: a name tells where a macro begins, `RETURN` ends it. Their commands work on cells, charts
(`GALLERY.LINE`), pivot tables (`PIVOT.ADD.FIELDS`), drawn objects (`CREATE.OBJECT`), menus and toolbars (`ADD.BAR`), and dialogs
described in cells (`DIALOG.BOX`), which reach the host as those of modules do (`ShowForm`). A command with a question mark asks the
host for Excel's own dialog (`ShowDialog`). `RunsMacroSheets = false` turns all of it off.

```csharp
using var old = Workbook.Create("Data");
var steps = old.AddMacroSheet();
steps.SetFormula("A1", "=FORMULA(6*7,Data!B2)");
steps.SetFormula("A2", "=RETURN(Data!B2+1)");
old.Names.Set("Answer", $"={steps.Name}!$A$1");
var runner = new ExcelApplication(new Quiet());
runner.Open(old);
Console.WriteLine($"{await runner.RunAsync("Answer")}, {old.Sheets[0]["B2"]}");   // 43, 42

class Quiet : IExcelHost;                               // a host that allows nothing
```

## Events

`ExcelApplication` is the program a macro sees, with all workbooks open in it. Tell it what the user does, and the
procedures for it run. Macros of a file run only where the program allows it. Workbooks that macros make or open are set
in the fonts of the workbook opened first, or in those of `ExcelApplication.Fonts`.

```csharp
var desk = new Desk();                                  // answers what reaches beyond the workbook: see below
var excel = new ExcelApplication(desk);                 // without a host all of that is refused
excel.Open(book);
excel.EnableMacros(book);
var report = book.Sheet("Report")!;
macros[report.CodeName!]!.Code = """
    Private Sub Worksheet_Change(ByVal Target As Range)
        If Target.Column = 1 Then Target.Offset(0, 1).Value = UCase(Target.Text)
    End Sub
    """;
await excel.EnterAsync(report, new CellRef(0, 0), "north");
await excel.EnterAsync(report, new CellRef(0, 2), "=Tax(200)");     // macros calculate in cells, too
Console.WriteLine($"{report["B1"].Text} {report["C1"].Number}");    // NORTH 38
```

What macros make are the same objects your program works with:

```csharp
macros.Add(VbaModuleKind.Standard, "Sums", """
    Sub Show()
        Set pt = ActiveWorkbook.PivotCaches.Create(xlDatabase, "Table1").CreatePivotTable(Sheets("Report").Range("E3"), "Sums")
        pt.PivotFields("Town").Orientation = xlRowField: pt.AddDataField pt.PivotFields("Sum"), "Total"
        ActiveWorkbook.SlicerCaches.Add2(pt, "Town").Slicers.Add Sheets("Report"), , "Towns", "Town", 10, 300, 120, 140
    End Sub
    """);
book.History.Begin();                                   // from here on steps are kept
await excel.RunAsync("Sums.Show");
Console.WriteLine($"{report.PivotTables.Count} pivot table, {report.Drawings.Count} slicer, sum {report["F7"].Number}");   // 1 pivot table, 1 slicer, sum 15
```

`SelectAsync`, `ActivateAsync`, `DoubleClickAsync`, `SaveAsync`, `CloseAsync` and their like raise the events of what they
do; `ClickAsync` runs the macro of an object, `PressAsync` that of a key, `RunDueAsync` what `OnTime` asked for. A macro that
does not end is stopped by a `CancellationToken` or `StepLimit`.

Charts and windows have such calls as well: `SelectAsync(chart, part)`, `MouseAsync`, `DoubleClickAsync` and `ResizedAsync` for
the events of a chart, `ActivateAsync(book, window)` where a workbook has several windows. `DefaultChart` and `ChartTemplates` are
what macros take as the user's own chart kinds.

## Dialogs

Dialogs run and are drawn. The host gets a `FormWindow`: draw its `Render` at each `Changed`, and pass on the mouse and the
keys. The macro waits until a modal dialog is closed. `ControlsOf` gives the ActiveX controls of a sheet the same way.

```csharp
var ask = macros.Add(VbaModuleKind.Form, "Ask", """
    Private Sub Go_Click()
        Sheets("Report").Range("A3") = Who.Text
        Unload Me
    End Sub
    """).Form!;
ask.Add(VbaControlKind.TextBox, "Who");
ask.Add(VbaControlKind.CommandButton, "Go")["Default"] = true;
macros.Add(VbaModuleKind.Standard, "Orders", "Sub Order()\r\n  Ask.Show\r\nEnd Sub");

var run = excel.RunAsync("Orders.Order");               // waits for the dialog
await desk.Shown!.TextAsync("Anna");
await desk.Shown.KeyAsync(13);                          // Enter pushes the default button
await run;
Console.WriteLine($"{desk.Shown.IsOpen} {report["A3"]}");   // False Anna

class Desk : IExcelHost
{
    public FormWindow? Shown;
    public void ShowForm(FormWindow window) => Shown = window;
}
```

`IExcelHost` also has the messages, questions, files, printing and links of macros, each with an answer that refuses.

## Building an editor for macros

`Compile` tells every mistake with its place. `VbaMachine` stops at breakpoints and goes on in single steps, with the calls,
their variables and lines evaluated where it stands (`VbaPause`); `VbaEditor` colors a line, writes it as Office's editor
does when it is left, and suggests what may follow a dot. A machine runs without a workbook, too.

```csharp
var project = new VbaProject("Sample");
project.Add(VbaModuleKind.Standard, "Module1", """
    Function Total(ParamArray parts()) As Double
        Dim part
        For Each part In parts: Total = Total + part: Next
    End Function
    Sub Wrong()
        Totl = Totals(1)
    End Sub
    """);
var machine = new VbaMachine(project);
foreach (var mistake in machine.Compile())
    Console.WriteLine($"{mistake.Module}, line {mistake.Line + 1}");   // Module1, line 6
Console.WriteLine(machine.Run("Total", 1200, 34.5).ToText());       // 1234.5
```

## Queries

`book.Queries` holds the queries of Power Query, `Load` puts the rows of one into a table, a range, a pivot table or the
data model, and `book.Refresh()` is "Refresh All". Columns, formats, sorts and filters the user added stay.

```csharp
var orders = book.AddSheet("Orders");
orders.PasteText("A1", "Item\tCount\nPens\t40\nInk\t2");
orders.AddTable("A1:B3", "Orders");
var query = book.Queries.Add("Large", """
    let Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content],
        Kept = Table.SelectRows(Source, each [Count] > 10)
    in  Kept
    """);
var table = query.Load(LoadPlace.Table(orders, "D1")).Table!;
orders.Enter("A4", "Paper");
orders.Enter("B4", "12");
var result = book.Refresh()[0];
Console.WriteLine($"{table.Range}: {result.Rows} rows, the last {orders["D3"].Text}");   // D1:E3: 2 rows, the last Paper
query.Steps["Kept"].Formula = "Table.SelectRows(Source, each [Count] < 10)";
Console.WriteLine($"{table.Refresh().Rows}: {orders["D2"].Text}");  // 1: Ink
```

The first steps are written as "Get Data" does it: `AddFromTable`, `AddFromName`, `AddFromText`, `AddFromWorkbook`,
`AddFromPdf` for a table or page of a PDF, `AddFromFolder` for a list of files, `AddFromFiles` for all of them in one table
("Combine Files"), and `AddFromValues` for what somebody types. `Edit` writes further steps as Excel's editor does, and a
preview shows them before anything is loaded: its columns with their profiles, its first rows, and what is wrong in a cell.

```csharp
var shop = book.AddSheet("Shop");
shop.PasteText("A1", "Item\tRegion\tAmount\nPens\tNorth\t40\nInk\tSouth\t2\nPens\tSouth\t8");
var totals = book.Queries.AddFromTable(shop.AddTable("A1:C4", "Shop"), "Totals");
var edit = totals.Edit();
edit.FilterValues("Region", "North", "South");
edit.GroupBy(["Item"], StepAggregate.Sum("Total", "Amount"));
edit.Sort("Total", descending: true);
var preview = await totals.PreviewAsync();
Console.WriteLine($"{preview.Columns[1].Name} of {preview.Rows[0][0].Text}: {preview.Rows[0][1].Text}");   // Total of Pens: 48
Console.WriteLine(string.Join(", ", totals.Steps.Select(s => s.Name)));   // Source, Changed Type, Filtered Rows, Grouped Rows, Sorted Rows
```

## Files, addresses, databases

Queries and connections read what a program adds to `book.Connections.Sources`; everything else is refused.

```csharp
book.Connections.Sources.Add(new Files());
var sums = book.AddSheet("Sums");
book.Queries.Add("Sales", """
    let Source = Table.PromoteHeaders(Csv.Document(File.Contents("C:\data\sales.csv"), [Delimiter=";"])),
        Typed = Table.TransformColumnTypes(Source, {{"Amount", type number}})
    in  Table.Group(Typed, {"Region"}, {{"Sum", each List.Sum([Amount]), type number}})
    """).Load(LoadPlace.Table(sums, "A1"));
Console.WriteLine($"{sums["A2"].Text}: {sums["B2"].Number}");       // North: 15

class Files : IConnectionSource                         // what the workbook may reach
{
    public ValueTask<SourceTable?> Read(ConnectionRequest asked, CancellationToken cancel) => new((SourceTable?)null);
    public ValueTask<byte[]?> Fetch(ConnectionRequest asked, CancellationToken cancel) =>
        new(asked.ConnectionString == @"C:\data\sales.csv" ? "Region;Amount\nNorth;10\nSouth;20\nNorth;5"u8.ToArray() : null);
}
```

`Read` answers with the rows of a database, `Fetch` with the bytes of a file or a page. `ToConnectionFile` gives a connection as
an `.odc` file, `Connections.AddFile` takes one.

## Live values and Python

Formulas ask for more than cells: `RTD` and links to programs (`=Prices|Bank!Euro`) for values that change by themselves,
`WEBSERVICE` for a page, `IMPORTTEXT` and `IMPORTCSV` for files of text, functions of your own for what a service answers, and
cells may take their value from Python code.
Your program gives the answers, for pages and files in `Fetch` as above. Without one, cells keep what the file says.

```csharp
var live = book.AddSheet("Live");
live.SetFormula("A1", "=RTD(\"prices\",\"\",\"EUR\")*2");
book.Live.Source = topic => topic.Program == "prices" ? 1.25 : null;   // null: not known here
book.Recalculate();
book.Live.Set(book.Live.Topics[0], 1.5);                // a new value came
book.RegisterFunction("TRANSLATE", async (call, cancel) =>
{
    await Task.Delay(10, cancel);                       // a service on the web
    return "Hallo";
});
live.SetDynamicFormula("A2", "=TRANSLATE(\"Hello\",\"en\",\"de\")");
(live["B1"], live["B2"]) = (3, 4);
live.SetPython("A3", "xl(\"B1:B2\").sum()");
book.Python.Runner = new Interpreter();
await book.RecalculateAsync();                          // waits for all that is under way
Console.WriteLine($"{live["A1"]} {live["A2"].Text} {live["A3"]}");     // 3 Hallo 7

class Interpreter : IPythonRunner                       // stands for a real one
{
    public ValueTask<PythonAnswer> Run(PythonRun run, CancellationToken cancel) =>
        new(PythonAnswer.Of(run["B1:B2"].ToArray().Cast<CellValue>().Sum(v => v.Number)));
}
```

`Recalculate` alone leaves such cells `#BUSY!` until a later calculation finds the answer. Python cells run in their order and
share one memory, as in Excel; `PythonRun` has the code and the values it reads.

Which server, program or page is asked, and what code runs, stands in the file and comes from whoever made it. Answer only for
names you know, start nothing because a workbook names it, and keep Python away from files and the network.

## The language M alone

Formulas are read, changed and evaluated without a workbook, too. A step is added as Excel's editor does it, and the rest
of the text stays as it was.

```csharp
var section = MashupSection.Parse("""
    section Section1;
    shared Goods = {[Item = "Pen", Price = 1.23, Count = 10], [Item = "Ink", Price = 9.5, Count = 2]};
    shared Worth = let Sums = List.Transform(Goods, each [Price] * [Count]), Total = List.Sum(Sums) in Total;
    """);
var worth = MashupFormula.Parse(section.Formula("Worth")!);
worth.AddStep("Rounded", "Number.Round(Total)");
section.SetFormula("Worth", worth.Text);
var engine = new MashupEngine();
engine.Load(section);
Console.WriteLine($"{engine.ValueOf("Worth")} by {string.Join(", ", worth.Steps.Select(s => s.Name))}");   // 31 by Sums, Total, Rounded
```

## Data models

`book.Model` is the workbook's data model. Tables, ranges and queries go into it, relationships join them, and pivot tables,
slicers and cube functions ask it. `book.Refresh()` fills it anew and calculates.

```csharp
var (colors, view) = (book.AddSheet("Colors"), book.AddSheet("View"));
colors.PasteText("A1", "Color\tAmount\nRed\t10\nBlue\t20\nRed\t5");
book.Model.AddTable(colors.AddTable("A1:B4", "Sold")).AddMeasure("Total", "SUM(Sold[Amount])");
var pivot = view.AddPivotTable("A3", book.Model, "ByColor");
pivot.AddRowField("Sold[Color]");
pivot.AddDataField("[Total]");
view.Enter("D3", "=CUBEVALUE(\"ThisWorkbookDataModel\",\"[Measures].[Total]\",\"[Sold].[Color].&[Red]\")");
colors.Enter("B2", "100");
book.Refresh();
Console.WriteLine($"{view.Text("A5")} {view.Text("B5")}, {view.Text("D3")}");   // Red 105, 105
```

A pivot table on the model tells the formula of a value (`DataFormula`), shows one item by another field, as "Quick Explore"
does (`DrillTo`), groups dates by years, quarters and months (`AddDateFields`), and shows sets of members written in MDX
(`AddSet`). A chart can ask the model without a table on any sheet:

```csharp
var days = book.AddSheet("Days");
days.PasteText("A1", "Day\tItem\tAmount\n2024-11-03\tPen\t10\n2025-02-11\tInk\t20\n2025-08-30\tPen\t30");
book.Model.AddTable(days.AddTable("A1:C4", "Visits"));
var byItem = view.AddPivotTable("G3", book.Model);
byItem.AddRowField("Visits[Item]");
byItem.AddDataField("Visits[Amount]");
Console.WriteLine(byItem.DataFormula("H5"));            // GETPIVOTDATA("[Measures].[Sum of Amount]",$G$3,"[Visits].[Item]","[Visits].[Item].&[Pen]")
Console.WriteLine(byItem.DrillTo(byItem.Field("Visits[Item]")!.Item("Pen")!, "Visits[Day]").Items.Count);   // 2
var periods = view.AddPivotChart(ChartKind.Column, book.Model, "J2").PivotTable!.AddDateFields("Visits[Day]");
Console.WriteLine(string.Join(", ", periods.Select(f => f.Caption)));   // Day (Year), Day (Quarter), Day (Month)
```

Tables of a database, a feed or a file go into the model without a query and without a sheet. The connection names them, or
has a statement; your source answers for each and may say which columns point to another table. What it names later comes with
the next refresh.

```csharp
book.Connections.Sources.Add(new Shop());
var outside = book.Connections.Add("Shop", ConnectionKind.OleDb, "Provider=Shop;Data Source=shop", "\"Products\",\"Sales\"", CommandKind.Tables);
outside.Load(LoadPlace.RelatedModel);                   // LoadPlace.Model leaves the relationships out
Console.WriteLine(string.Join(", ", outside.ModelTables.Select(t => $"{t.Name}: {t.Rows}")));   // Products: 2, Sales: 3
Console.WriteLine($"{book.Model.Calculate("SUMX(Sales, Sales[Pieces] * RELATED(Products[Price]))")}");   // 46

class Shop : IConnectionSource
{
    public ValueTask<SourceTable?> Read(ConnectionRequest asked, CancellationToken cancel) => new(asked.Command switch
    {
        "Products" => new SourceTable([new("Name", SourceType.Text), new("Price", SourceType.Number)], [["Pen", 2], ["Cup", 6]]),
        "Sales" => new SourceTable([new("Name", SourceType.Text), new("Pieces", SourceType.WholeNumber)], [["Pen", 5], ["Cup", 4], ["Pen", 6]])
            { References = [new("Name", "Products", "Name")] },
        _ => null,
    });
}
```

Where a pivot table shows columns of tables no relationship joins, `book.Model.DetectRelationships(pivot)` finds one by names and
values, as Excel's "Auto-Detect" does. Slicers filter pivot tables on sheets and those behind charts, and a hierarchy gets one
slicer for each level.

Cube functions and pivot tables of a server ask `book.CubeProvider`, which is yours.

## DAX

A model calculates measures under filters, calculated columns and tables, and whole queries (`Evaluate`). `Group` and
`Cells` give many values in one pass; an error stands in its cell. A model needs no workbook.

```csharp
var model = new DataModel();
var goods = model.AddTable("Goods");
goods.AddColumn("Name", ModelData.From(ModelType.Text, ["Pen", "Cup"]));
goods.AddColumn("Price", ModelData.From(ModelType.DecimalNumber, [1.5, 4.0]));
var sales = model.AddTable("Sales");
sales.AddColumn("Name", ModelData.From(ModelType.Text, ["Pen", "Cup", "Pen"]));
sales.AddColumn("Pieces", ModelData.From(ModelType.WholeNumber, [10, 3, 6]));
model.Relate(sales["Name"]!, goods["Name"]!);
sales.AddMeasure("Total", "SUMX(Sales, Sales[Pieces] * RELATED(Goods[Price]))").Format = "0.00";
sales.AddMeasure("Share", "DIVIDE([Total], CALCULATE([Total], ALL(Goods)))").Format = "0 %";
var shares = model.Group([goods["Name"]!], ["[Total]", "[Share]"]);
Console.WriteLine($"{shares.Text(1, 0)}: {shares.Text(1, 1)}, {shares.Text(1, 2)}");   // Pen: 24.00, 67 %
```

## How it is checked

Excel was asked 110,000 questions about the macro language, the dialogs, its objects, M and DAX; they and the answers lie in
[tests/corpus/xlsx/questions](../tests/corpus/xlsx/questions/README.md).

## What is missing

- Macros: `PivotTable.Format` with the reports of Excel 2003, permissions and research, new documents of other programs. XML
  of one's own is not checked against schemas. An object that was cut stays on its sheet until it is pasted or the macro ends.
- Charts in macros: where titles, legends and plots stand is reckoned and can lie a point or two beside Excel's.
- Macro sheets: `CALL`, `REGISTER`, DDE, files opened by `FOPEN`, mail, printing and the editions of the Macintosh are always
  refused. Menus, toolbars and dialogs described in cells follow the documentation; they were not compared with Excel.
- Dialogs: controls that are not Microsoft's own.
- Queries: nothing is handed to a server to calculate, all steps run here. The command "Column From Examples". `Pdf.Tables`
  finds the tables of most files as Excel does; where texts stand without lines round them, in forms and in charts, some
  columns and rows are divided otherwise.
- Data models: calculation groups, the functions for weeks that need a calendar of the model, pictures of key figures, sets
  that hold measures.
- Databases, services on the web and Python are asked through the program around the engine only.
