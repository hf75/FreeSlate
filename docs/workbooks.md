# Working with workbooks

FreeSlate opens Excel workbooks, calculates them, shows and prints their sheets, changes them as Excel does and saves
them again. It has no window of its own: this is the engine a spreadsheet application puts its window around. The
guide goes through what such an application needs, in the order it needs it. The samples belong together: each goes on
with the `book` and the `sheet` of the ones before. Macros, Power Query and the data model have
[a guide of their own](macros-queries-models.md).

Rows and columns count from 0 (`sheet[0, 0]` is A1); most methods also take names of cells and ranges (`"A1"`,
`"B2:D9"`, `"C:C"`, `"2:4"`). What Excel refuses throws an `InvalidOperationException` and leaves the workbook as it was.

- [Opening and saving](#opening-and-saving)
- [Values and formulas](#values-and-formulas)
- [Pictures, check boxes and data types in cells](#pictures-check-boxes-and-data-types-in-cells)
- [What a user types](#what-a-user-types)
- [Formulas taken apart](#formulas-taken-apart)
- [Showing a sheet](#showing-a-sheet)
- [Editing](#editing)
- [Assumptions, views, XML](#assumptions-views-xml)
- [Formats](#formats)
- [Tables, pivot tables, charts](#tables-pivot-tables-charts)
- [Working together](#working-together)
- [Pages](#pages)
- [Other formats](#other-formats)
- [Functions of your own](#functions-of-your-own)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Opening and saving

```csharp
using FreeSlate;
using FreeSlate.Drawing;
using FreeSlate.Skia;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sharing;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Styles;

using var book = Workbook.Create("Sales", "Rates");     // or Workbook.Open("book.xlsx", password: "…")
var sheet = book.Sheets[0];
```

`Workbook.Open` looks at the content of a file, not at its name:

| Files | Read | Written |
|---|---|---|
| `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`, also with a password | yes | yes |
| `.ods`, its template `.ots`, also with a password, and `.fods` ([OpenDocument](opendocument.md), LibreOffice) | yes | yes |
| `.odb` (a database of LibreOffice), its tables as sheets, its queries, forms and reports in [`book.Database`](opendocument.md#databases) | yes | yes |
| `.csv` and other texts | yes | sheet by sheet, `SaveCsv` |
| `.xlsb`, also with a password | yes | yes |
| `.xls`, also with a password | from Excel 2 of 1987 on | as Excel 97 to 2003 write it |

`book.Save(path)` writes the kind the name asks for. What was not changed stays as it was, byte for byte, and so does
what the engine does not act on. [Other formats](#other-formats) tells what an older format cannot hold.

## Values and formulas

```csharp
sheet["A1"] = "Item";
sheet["B1"] = "Price";
sheet["C1"] = "Count";
sheet["A2"] = "Pens";
sheet["B2"] = 1.2;
sheet["C2"] = 40;
sheet["A3"] = "Paper";
sheet["B3"] = 4.5;
sheet["C3"] = 12;
sheet.SetFormula("E1", "SUMPRODUCT(B2:B3,C2:C3)");      // in English with commas, as files store formulas
sheet.SetDynamicFormula("E2", "SORT(A2:C3,3)");         // spills into the cells below and beside it
book.Calculate();

Console.WriteLine(sheet["E1"].Number);                  // 102
Console.WriteLine(sheet["E2"].Text);                    // Paper
Console.WriteLine(book.Evaluate("MAX(B:B)", sheet).Number);   // 4.5
```

A cell gives a `CellValue`: a number, a text, a logical value, an error or nothing. `Calculate` calculates everything;
`Recalculate` only what depends on the cells changed since. All functions of Excel's list are there; those that ask a
server keep the values the file has, those of cubes ask the workbook's data model. `book.WorksheetFunctions` lists them
with their parameters, for a dialog.

What no cell of Excel can hold, none holds here: a text or a note ends after 32,767 characters, and what is no number becomes
`#NUM!`. A formula of more than 8,192 characters throws a `FormatException`, a name Excel would not take an `ArgumentException`.

Formulas are given without the prefixes files have before newer functions and the names of `LET`; a table or a function may
stand by its name alone. `Evaluate` takes them the same way.

```csharp
sheet.SetDynamicFormula("E6", "LET(costs,B2:B3*C2:C3,REDUCE(0,costs,MAX))");
book.Recalculate();
Console.WriteLine($"{sheet["E6"].Number}: {sheet.Formula("E6")}");   // 54: =_xlfn.LET(_xlpm.costs,B2:B3*C2:C3,_xlfn.REDUCE(0,_xlpm.costs,_xleta.MAX))
```

The engine calculates when it is told to. `CalculationMode` says when Excel would, `NeedsCalculation` whether anything
waits; `sheet.Calculate` calculates one sheet or a range. A formula that leads back to itself keeps the value it holds until
`Iterate` allows it. `CompatibilityVersion` says by which of Excel's versions the text functions count characters.
`PrecisionAsDisplayed` makes every number what its cell shows, for good. A formula may name another workbook as a user types
it: the engine asks `LinkOpener` for it and keeps the values its formulas read. `UpdateLink`, `ChangeLink` and `BreakLink` do
what Excel's commands do.

```csharp
using var partner = Workbook.Create("One");
partner.Sheets[0]["A1"] = 10.0;
book.LinkOpener = path => path.EndsWith("Partner.xlsx") ? partner : null;   // the engine opens no file itself
sheet.SetFormula("G1", "'C:\\Reports\\[Partner.xlsx]One'!A1/4");
Console.WriteLine(book.NeedsCalculation);               // True
book.Recalculate();
Console.WriteLine($"{sheet["G1"].Number} from {book.LinkSources[0].Path}");   // 2.5 from C:\Reports\Partner.xlsx
```

## Pictures, check boxes and data types in cells

A cell may hold more than a number or a text: an entity with fields, a picture, a link, a number with a format of its
own. Formulas read the fields, sorts and filters go by them. Check boxes are a format of cells that hold TRUE or FALSE.

```csharp
var towns = book.AddSheet("Towns");
towns["A1"] = RichValue.Entity("Oslo", [new RichField("Population", 700_000) { NumberFormat = "#,##0" }, new RichField("Country", "Norway")]);
towns["A2"] = RichValue.Entity("Bern", [new RichField("Population", 135_000) { NumberFormat = "#,##0" }]);
towns.Enter("B1", "=A1.Population");
towns.InsertPictureInCell("C1", File.ReadAllBytes("flag.png"), "The flag of Norway");
towns.AddCheckBoxes("D1:D2");
towns.Toggle("D1");
towns.Sort(RangeRef.Parse("A1:D2"), [new SortField(0) { Field = "Population" }], SortHeader.No);
book.Recalculate();
Console.WriteLine($"{towns.Text("A2")}: {towns.Text("B2")}, {towns["D2"]}");   // Oslo: 700,000, TRUE
```

`RichValue(cell)` gives what a cell holds with its fields. The function `IMAGE` and pictures from the web ask
`book.PictureSource`, a function of yours from an address to the bytes of a picture: the engine fetches nothing itself.

## What a user types

`Enter` takes a text as Excel takes it from the keyboard: numbers, dates, percentages, formulas in the user's language,
with the number format such an entry brings along. The language is the workbook's `Culture`: names of functions, dates,
currencies and the order of words in 36 languages and 338 regions. A column nobody gave a width grows where a number does
not fit.

```csharp
book.Culture = Culture.Get("de-DE");
sheet.Enter("A6", "12,5 %");
sheet.Enter("A7", "24.12.2026");
sheet.Enter("A8", "=RUNDEN(A6*B3;2)");
book.Recalculate();

Console.WriteLine(sheet.Text("A6"));                    // 12,50%
Console.WriteLine(sheet.Text("A7"));                    // 24.12.2026
Console.WriteLine(sheet.Formula("A8"));                 // =ROUND(A6*B3,2)
Console.WriteLine(sheet.EntryText("A8"));               // =RUNDEN(A6*B3;2)
book.Culture = Culture.EnUS;
```

`EntryText` is what the formula bar shows. While a formula is being typed, `Draft` tells what stands where (to color the
ranges), what the letters before the cursor may become, and what F4 or a click on a cell make of it:

```csharp
var draft = sheet.Draft("B8", "=SUM(B2:B3");
Console.WriteLine(draft.Suggest(3).Any(s => s.Text == "SUBTOTAL"));   // True
Console.WriteLine(draft.CycleAbsolute(9, out var caret).Text);   // =SUM($B$2:$B$3
```

`sheet.CompleteEntry(row, column, "Pe")` completes a text from the entries above, `sheet.Choices("B2")` gives the list
that drops down at a cell, and `sheet.Accepts(row, column, value)` tells whether its validation allows a value. A list typed
into the validation itself (`DataValidation.List("Red", "Green, light")`) has its texts in `Entries`.

## Formulas taken apart

`ReferenceStyle.R1C1` on `Formula`, `SetFormula`, `Address` and names reads and writes formulas with cells named by
numbers; `book.ReferenceStyle` switches what a user sees and types. `ErrorChecks` tells which of Excel's ten checks a cell
fails, `ErrorMarks` what the green mark in its corner stands for, `NextError` where the next such cell is. `EvaluateSteps`
works a formula out one operation at a time.

```csharp
var look = book.AddSheet("Look");
for (var row = 1; row <= 4; row++)
    look.Enter($"A{row}", $"{row * 10}");
look.Enter("B1", "=SUM(A1:A3)*IF(A1>5,2,1)");
book.Recalculate();
Console.WriteLine($"{look.Formula("B1", ReferenceStyle.R1C1)} {look.ErrorMarks("B1")}");   // =SUM(RC[-1]:R[2]C[-1])*IF(RC[-1]>5,2,1) OmittedCells
var work = look.EvaluateSteps("B1");
work.Evaluate();
Console.WriteLine($"{work.Text}, next {work.Part}");    // =60*IF(A1>5,2,1), next A1
```

## Showing a sheet

A `SheetWindow` is a view of a sheet in pixels: the cells with their formats, conditional formats and drawings, headings,
frozen panes, outline symbols, filter buttons, the selection. `Paint` gives a scene for the Skia backend or as SVG.

```csharp
sheet.FreezePanes(1, 0);
var window = new SheetWindow(sheet, 800, 400) { Zoom = 150 };
File.WriteAllBytes("window.png", SkiaScene.Png(window.Paint()));      // or SkiaScene.Draw(scene, canvas)

var hit = window.HitTest(200, 60);                      // what lies under the mouse
Console.WriteLine($"{hit.Part} {hit.Cell}");            // Cell B2
sheet.Select("B2:C3");
window.ScrollIntoView(RangeRef.Parse("H40"));
```

`HitTest` also finds the edges between headings, the fill handle, drawings and buttons; `Bounds` tells where a range or a
drawing lies. `sheet.Jump(cell, Direction.Down)` is Ctrl and an arrow key, `CurrentRegion` Ctrl+A, `Special` "Go To
Special". With `sheet.View = sheet.View with { Formulas = true }` the window shows formulas instead of values.

A sheet can run from right to left: `View.RightToLeft` puts the first column at the right, in windows and on pages, and
places and hit tests follow. Cells take their reading order from their text, or from `ReadingOrder` in a `FormatChange`.
Phonetic guides belong to a text (`SetPhonetic`); `book.DrawsPhonetics` draws them where cells show them.

`View.Mode` shows a sheet in Excel's three views. `PageLines` are the lines of the page break preview, `MovePageLine` does
what dragging one does; in the page layout `HitTest` also tells headers and footers. `SetBackgroundPicture` puts a picture
behind the cells, and `NewWindow` opens another window onto the workbook.

```csharp
var numbers = book.AddSheet("Numbers");
for (var row = 0; row < 120; row++)
    numbers.SetValue(row, 0, row + 1);
numbers.MovePageLine(numbers.PageLines.First(l => l.Rows && l.Kind == PageLineKind.Automatic), 40);
Console.WriteLine(string.Join(", ", numbers.PageLines.Where(l => l.Rows).Select(l => $"{l.Kind} {l.At}")));   // ByHand 40, Automatic 90, FirstEdge 0, LastEdge 120
numbers.View = numbers.View with { Mode = SheetViewMode.PageLayout };
```

Each window has a view of its own of every sheet. In the page layout `PageTexts` tells where headers and footers are typed,
and `MovePageEdge` drags a margin.

```csharp
var second = book.NewWindow();                                    // its own zoom, panes and selection on each sheet
var other = new SheetWindow(numbers, 800, 400, window: second) { Zoom = 60 };
other.FreezePanes(1, 0);
other.Keep();                                                     // its zoom and scrolled cell, for the file
book.ArrangeWindows(WindowArrangement.Tiled, 0, 0, 1440, 774);    // book.Windows tells the places
var pages = new SheetWindow(numbers, 800, 600);                   // the first window, in the page layout
var header = pages.PageTexts.First(t => !t.IsFooter && t.Part == 2);
pages.SetPageText(header, "Page &P of &N");                       // header.Bounds is where the user types
Console.WriteLine($"{numbers.View.Zoom} {other.View.Zoom}, frozen {numbers.FrozenRows}, {numbers.PageSetup.Header.Center}");   // 100 60, frozen 0, Page &P of &N
```

Controls of the Forms toolbar have a value, a linked cell and entries. `Click` and `Choose`, or the mouse of a
`SheetWindow` (`Press`, `Move`, `Release`), change the control and its cell together. Every object can show a cell
(`Formula`), call a macro (`Macro`) or carry a `Link`; `HitTest` names them, and your program acts on them.

```csharp
var form = book.AddSheet("Form");
foreach (var (row, color) in new[] { "Red", "Green", "Blue" }.Index())
    form[row, 7] = color;
form.SetFormula("A2", "=INDEX(H1:H3,A1)");
var colors = form.AddControl(ControlKind.DropDown, 20, 60, 90, 18);
(colors.InputRange, colors.LinkedCell) = ("H1:H3", "A1");     // its entries, and the cell with the number of the chosen one
var sign = form.AddTextBox("", 130, 60, 80, 24);
(sign.Formula, sign.Macro) = ("=A2", "ShowColor");            // shows what the cell shows, and calls a macro of yours
colors.Choose(2);                                             // as a click in the open list does
book.Recalculate();
Console.WriteLine($"{form["A1"].Number} {sign.Text}");        // 2 Green
```

`AddActiveX` makes ActiveX controls. The same window works them and passes keys to the one that has them, until `Leave` or
a press beside it; with `DesignMode` they are chosen like other objects. Their macros hear every button of the mouse
(`Press` with `button`), and `Wheel` scrolls their lists and texts. A control of a form is worked by the left button alone: the
others choose it, and the wheel over it scrolls the cells, as in Excel.

```csharp
var order = book.AddSheet("Order");
var (gift, words) = (order.AddActiveX(VbaControlKind.CheckBox, 60, 6), order.AddActiveX(VbaControlKind.TextBox, 60, 30));
(gift.Caption, gift.LinkedCell, words.LinkedCell) = ("Gift", "A1", "A2");
var desk = new SheetWindow(order, 800, 400);
foreach (var control in new[] { gift, words })                // a click on each
{
    if (desk.Bounds(control.Drawing) is { } box && desk.Press(box.X + 8, box.Y + 8))
        desk.Release(box.X + 8, box.Y + 8);
}
desk.Type("With love");                                       // into the text box, which has the keys now
desk.Leave();
Console.WriteLine($"{order["A1"]} {order["A2"]}");            // TRUE With love
```

`AddModel` puts a 3D model (a binary glTF 2.0 file) on a sheet. Its `Pose` turns it and moves its camera, and its frame
goes with it as in Excel: as large as the model shows, or a window on it once the camera was moved or `AutoFit` is off.

```csharp
var chair = order.AddModel(File.ReadAllBytes("chair.glb"), 320, 20);
chair.Model3D!.Pose = chair.Model3D.Pose with { RotationX = 20, RotationY = 35 };
chair.Model3D.Pose = chair.Model3D.Pose.Turned('Z', 10);      // about its own axis
File.WriteAllBytes("chair.png", chair.Picture!);              // what programs show that know no models
```

`AddSmartArt` puts a SmartArt diagram on a sheet. Layouts, colors and styles go by the names or the ids of Office's; the
definitions behind them are our own, so that a diagram says the same in a look of its own, and Excel goes on with it as with
any other. Write its points as an `Outline` with a tab for every level, or add, move and change them one by one. Each change
arranges the diagram anew, a change of the cells it is sized with too; between `Hold` and its end that is done once.

```csharp
var plan = book.AddSheet("Plan").AddSmartArt("process1", 20, 20, 400, 160);
plan.Outline = "Draft\n\tText\n\tPictures\nReview\nPrint";
plan.Points[2].Text = "Print it";
plan.Points[2].Add("Send");                                   // behind it, on its level
(plan.Colors, plan.Style) = ("colorful1", "simple3");
plan.Layout = "chevron1";                                     // the same points in another layout
Console.WriteLine(string.Join(", ", plan.AllPoints.Select(p => $"{p.Level} {p.Text}")));   // 1 Draft, 2 Text, 2 Pictures, 1 Review, 1 Print it, 1 Send
```

Notes are boxes beside their cells. `SetNote` writes one, `NoteBox` places and dresses it: all outlines of Excel's older
shapes, fills, lines, shadows, margins, turned text. They show when the mouse is over their cell, or always (`Drawn`).

```csharp
sheet.SetNote("B2", "Was 3.90 until May", author: "Ann");
var note = sheet.NoteBox("B2")!;
(note.Outline, note.FitsText, note.Drawn) = ("cloudCallout", true, true);
note.Fill = RgbColor.FromHex("E2F0D9");
note.Margins = (12, 9, 12, 9);
note.BringToFront();
Console.WriteLine($"{note.Cell} {note.Outline}: {sheet.Note(1, 1)!.Text}");   // B2 cloudCallout: Was 3.90 until May
```

## Editing

Every change takes along what refers to the cells: formulas on all sheets, names, conditional formats, validations,
charts, tables. A step begun with `History.Begin` is taken back as a whole.

```csharp
book.History.Begin("Insert a row");
sheet.InsertRows(2);                                    // above the third row
sheet.PasteText("A3", "Ink\t7.25\t3");                  // cells from another program, taken as if typed
book.Recalculate();
Console.WriteLine($"{sheet.Formula("E1")} {sheet["E1"].Number}");     // =SUMPRODUCT(B2:B4,C2:C4) 123.75

book.History.Undo();
Console.WriteLine($"{sheet.Formula("E1")} {sheet["E1"].Number}");     // =SUMPRODUCT(B2:B3,C2:C3) 102
book.History.Redo();

sheet.Enter("H1", "Mon");
sheet.Fill("H1", "H1:H5");                              // dragging the fill handle
Console.WriteLine(sheet["H5"].Text);                    // Fri
sheet.Sort("A2:C4", new SortField(1, descending: true));               // by the second column, without the headings
Console.WriteLine($"{sheet["A1"].Text}, {sheet["A2"].Text}, {sheet["A3"].Text}");   // Item, Ink, Paper
Console.WriteLine(sheet.Replace("Pap", "Copy pap"));    // 1
```

There are also `MoveCells`, `CopyCells` with the options of "Paste Special", `ClearCells`, `InsertCells`, `FillSeries`,
`AutoFilter`, `AdvancedFilter`, `RemoveDuplicates`, `TextToColumns`, `Subtotal`, `GroupRows`, `GoalSeek`, `SetDataTable`,
`FindAll`, `Precedents` and `Dependents`. `CopyText` and `CopyHtml` give cells to other programs.

Flash Fill learns a column from the cells that are filled, "Apply Names" puts names into formulas, the arrows of the
auditing commands show what a formula reads, and `FilterChoices` gives the lines of a filter's menu.

```csharp
var people = book.AddSheet("People");
people.PasteText("A1", "Ada Lovelace\nAlan Turing\nGrace Hopper");
people["B1"] = "A. Lovelace";
people.FlashFill("B1:B3");
people["D1"] = 19;
people.SetFormula("E1", "=D1*2");
book.Names.Set("Price", "=People!$D$1");
people.ApplyNames("E1");
people.ShowPrecedents("E1");                            // a window draws the arrow
Console.WriteLine($"{people["B2"].Text}, {people["B3"].Text}; {people.Formula("E1")} from {people.Arrows[0].From[0].Range}");   // A. Turing, G. Hopper; =Price*2 from D1
people.AutoFilter("A1:B3");
Console.WriteLine(string.Join(", ", people.FilterChoices(1).Values.Select(c => $"{c.Text} {c.Count}")));    // Alan Turing 1, Grace Hopper 1
```

## Assumptions, views, XML

Scenarios, "Consolidate", custom views, named views of a sheet and XML maps work as in Excel. A named view filters and
sorts without changing what the sheet itself shows. An XML document becomes a table that later documents fill.

```csharp
look.Scenarios.Add("Twice as much", "A1", [20]).Show();
book.Recalculate();
Console.WriteLine(look["B1"].Number);                   // 140

using var shop = Workbook.FromXml("<shop><sale><what>Pens</what><sum>12.5</sum></sale><sale><what>Ink</what><sum>40</sum></sale></shop>");
shop.XmlMaps[0].Import("<shop><sale><what>Paper</what><sum>7</sum></sale></shop>", overwrite: false);
var sales = shop.Sheets[0];
sales.NamedSheetViews.Add("Over ten").Activate();
shop.Tables.First().AutoFilter(2, ColumnFilter.Matching(">10"));
Console.WriteLine($"{sales["B4"].Number}, hidden: {sales.IsRowHidden(3)}");   // 7, hidden: True
sales.NamedSheetViews.Exit();
Console.WriteLine(sales.IsRowHidden(3));                // False
var written = shop.XmlMaps[0].Export(out var fits);     // <shop> with its three sales
Console.WriteLine($"{written.Split('\n').Length} lines, fits its schema: {fits}");   // 14 lines, fits its schema: True
```

`Workbook.FlattenXml` lays a document out without a map, a column for each path in it, as Excel does when it opens one "as a
read-only workbook". `XmlMap.Export` writes what the cells and tables of a map hold as a document of its schema again, `ExportFile` as the bytes
of a file. `IsExportable` says whether that can be done, `ExportProblem` why not: a list within a list, for one, has no
place in a table. `XmlMap.Source` is the address a map's data comes from; `Refresh` asks the program's sources for the document
([files, addresses, databases](macros-queries-models.md#files-addresses-databases)) and fills the table anew. Programs
keep XML of their own in a workbook, which no user sees and which is found again by its namespace:

```csharp
book.CustomXml.Add("<order xmlns=\"urn:shop\"><number>4711</number></order>");
Console.WriteLine(book.CustomXml.FindByNamespace("urn:shop")[0].Document.Root!.Value);   // 4711
```

## Formats

A `FormatChange` holds the parts of a format to change; cells keep all others.

```csharp
sheet.Format("A1:C1", new FormatChange { Bold = true, Fill = CellFill.Solid(StyleColor.FromTheme(4, 0.6)) });
sheet.Format("B2:B4", new FormatChange { NumberFormat = "#,##0.00" });
sheet.SetBorder("A1:C4", BorderSides.Outline | BorderSides.Inside, BorderStyle.Thin);
sheet.SetNamedStyle("E1", "Good");
sheet.FormatText("A2", 0, 1, new FormatChange { FontColor = StyleColor.FromRgb(0xC00000) });   // one letter of a text
sheet.AutoFitColumns("A:C");

sheet.AddConditionalFormat("C2:C4", ConditionalRule.DataBar(StyleColor.FromRgb(0x638EC6)));
sheet.AddConditionalFormat("B2:B4", ConditionalRule.AboveAverage() with { Look = new FormatChange { Italic = true } });
sheet.SetValidation("C2:C4", DataValidation.Whole(ComparisonOperator.GreaterThan, 0.0));
Console.WriteLine(sheet.Accepts(1, 2, -1));             // False
Console.WriteLine(sheet.DisplayFormat("B2").Font.Italic);   // True
```

`AutoFormat` dresses a whole range as Excel's galleries of old did (`RangeDesign.List2`), and
`SetNamedStyle` takes a style of the workbook. `Style` tells the format a cell has, `DisplayFormat` the one it shows, with the looks of tables and conditional formats.

## Tables, pivot tables, charts

```csharp
var table = sheet.AddTable("A1:C4", "Sales");
sheet.Enter("D1", "Total");                             // typed beside the table: it grows by a column
sheet.Enter("D2", "=[@Price]*[@Count]");                // and the formula fills it
book.Recalculate();
Console.WriteLine($"{table.Range} {sheet.Formula("D4")}");            // A1:D4 =Sales[[#This Row],[Price]]*Sales[[#This Row],[Count]]

var rates = book.Sheet("Rates")!;
var pivot = rates.AddPivotTable("A3", "Sales");
pivot.AddRowField("Item");
pivot.AddDataField("Total", PivotFunction.Sum);
Console.WriteLine(rates["B7"].Number);                  // 123.75

var house = book.AddTableStyle("House", book.Styles.TableStyle("TableStyleMedium2"));    // a style of one's own, begun as a copy
house.Format(TableStylePart.HeaderRow, new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFC000)) });
table.StyleName = house.Name;
```

A pivot table keeps the formats of its parts wherever a refresh puts them. It shows the records behind a value, makes a
sheet for each item of a filter, groups its items, and can calculate fields of its own:

```csharp
pivot.Format("Item[Ink]", new FormatChange { Bold = true });      // the item, wherever the table puts it
var records = pivot.ShowDetails("B5");                  // on a sheet of their own
Console.WriteLine($"{records.Tables.First().Range}: {records["A2"].Text} {records["D2"].Number}");   // A1:D2: Ink 21.75
pivot.AddPageField("Count");
Console.WriteLine(string.Join(", ", pivot.ShowFilterPages("Count").Select(page => page.Name)));   // 3, 12, 40
```

A slicer is a box of buttons that filters a table or pivot tables, a timeline a band of days, months, quarters or years
for a field of dates. Both can stand on any sheet, and several can share a filter, their `Cache`. The window's `Click`,
`Drag` and `Wheel` do with them what the mouse does:

```csharp
var slicer = rates.AddSlicer(table, "Item", left: 300, top: 10);   // a button for each item of the column
slicer.Cache.Choose("Ink", "Pens");
Console.WriteLine(sheet.IsRowHidden(2));                // True
var board = new SheetWindow(rates, 800, 400);
board.Click(500, 65);                                   // as the user does: this one alone
Console.WriteLine(string.Join(", ", slicer.Items.Where(i => i.Chosen).Select(i => i.Caption)));   // Copy paper
slicer.Cache.ClearFilter();
```

`RowLines` and `ColumnLines` tell what each line of a pivot table stands for; a field is sorted by the values of one of them,
and `SwapAxes` turns the table.

A table whose filter buttons are switched off leaves its slicers out of date (`Cache.IsOutOfDate`): they show a bar with a
button instead of items until a click on it, or `Cache.Refresh`, brings the filter back.

Charts of all kinds of Excel are made and changed, the newer ones too, with the numbered styles and color schemes of
Excel's galleries and with shapes of their own. A saved file keeps the values its charts show; they are written anew where
cells changed.

```csharp
var chart = sheet.AddChart(ChartKind.Column, "A1:B4", "J2:P16");
chart.Title = "Prices";
chart.Style = Chart.StylesFor(chart.Kind)[3];           // as "Chart Styles" offers them
chart.ColorScheme = 14;                                 // and "Change Colors": one accent from dark to light
chart.AddTextBox("Since May", 60, 30, 80, 24);          // a shape in the chart, in points from its corner
var fall = look.AddChart(ChartKind.Waterfall, "A1:A4", "D2:J16");
fall.Series[0].Point(3).IsTotal = true;                 // this one stands on the axis
var line = look.AddChart(ChartKind.Line, "A1:A4", "L2:R16");
line.Series[0].AddTrendline(new Trendline(TrendlineKind.Linear) { Forward = 2 });
line.MoveToNewSheet("Outlook");                         // as "Move Chart" does
Console.WriteLine($"{fall.Kind} of {fall.Series[0].Values}, {line.Kind} on {line.Sheet.Name}");   // Waterfall of Look!$A$1:$A$4, Line on Outlook

sheet.AddSparklines("I2", "B2:D2", SparklineType.Line);
sheet.AddComment("A2", "Is this price right?", "Ann").Reply("Yes, since May.", "Ben");
```

A series can have a kind and an axis of its own. The looks of a chart are kept as a template (`.crtx`) and given to
others. A chart of a pivot table changes with it, with a table on a sheet or, on the data model, without one. `AddForecastSheet`
makes the sheet of Excel's command: the values, their forecasts with bounds, and a chart.

```csharp
var template = chart.ToTemplate().ToArray();            // the bytes of a .crtx file
var mixed = sheet.AddChart(ChartKind.Column, "A1:C4", "R2:X16");
mixed.Apply(ChartTemplate.Open(template));
(mixed.Series[1].Kind, mixed.Series[1].OnSecondAxis) = (ChartKind.Line, true);
mixed.Series[0].Labels = new DataLabels { Value = true };
mixed.Series[0].LabelOutline = "wedgeRectCallout";      // in callouts
var totals = rates.AddPivotChart(ChartKind.Column, pivot, "J2:P16");
Console.WriteLine($"{mixed.Series.Count} series, one a {mixed.Series[1].Kind}; {totals.PivotTable!.Name}, buttons: {totals.ShowsFieldButtons}");   // 2 series, one a Line; PivotTable1, buttons: True

var visits = book.AddSheet("Visits");
visits.PasteText("A1", "Month\tVisits");
for (var month = 1; month <= 12; month++)
    (visits[month, 0], visits[month, 1]) = (month, 100 + 10 * month);
var ahead = book.AddForecastSheet(visits, "A2:A13", "B2:B13", new ForecastOptions { End = 15 });
book.Recalculate();
Console.WriteLine($"{ahead.Charts.Count()} chart, month 15: {ahead["C16"].Number:0}");   // 1 chart, month 15: 250
```

LibreOffice draws a line at the mean of a series (`ShowsMean`, with its look in `MeanLook`). Excel has none: it shows the chart without
that line, and drops it when it saves the workbook.

`Chart.Layout` tells where the title, the plot, each column and each label lie, and which of them is at a point.

## Working together

A shared workbook keeps who changed what. `TrackedChanges` lists it as Excel's sheet "History" does; `AcceptChanges` and
`RejectChanges` settle it, with filters by time, user and place, and later changes that build on a rejected one go with
it. `UserName` is the program's to give.

```csharp
using var common = Workbook.Create("Stock");
var stock = common.Sheets[0];
(stock["A1"], stock["B1"], stock["A2"], stock["B2"]) = ("Item", "Price", "Pens", 1.2);
common.UserName = "Ann";
common.Share();
stock["B2"] = 1.5;
using var shared = Workbook.Open(common.ToArray());
foreach (var change in shared.TrackedChanges())
    Console.WriteLine($"{change.Who}: {change.Place} {change.Old} {change.New}");   // Ann: B2 1.2 1.5
shared.RejectChanges(new TrackedChangeFilter { Who = "Ann" });
Console.WriteLine(shared.Sheets[0]["B2"].Number);       // 1.2
```

`MergeChanges` takes over what was changed in a copy of a shared workbook, contents and formats; where both changed a cell, the
copy's content counts and the workbook's own format, as in Excel. `HistoryDays` and `ForgetChanges` say how long the history
goes back. Before a workbook is handed on, `CountUnseen` tells what its reader would not see, and `RemoveUnseen`
takes it out: hidden sheets, lines and objects, headers and footers, XML of programs.

```csharp
stock.HideRows(1, 1);
Console.WriteLine($"{common.CountUnseen(UnseenContent.HiddenLines)} hidden");   // 1 hidden
```

`VerifySignatures` says who signed a file and whether it is still what was signed; the program names the roots it trusts.
[Signatures](signatures.md) tells how workbooks and their macros are signed, and how a line on a sheet is.
`ReserveWriting` and `CheckWriting` keep and test the password for writing, `IsFinal` marks a workbook as final.

## Pages

`Workbook.Pages` gives the pages as Excel prints them, `PageRanges` the cells of each page of a sheet.

```csharp
sheet.PageSetup = sheet.PageSetup with { Orientation = PageOrientation.Landscape, Footer = new PageText("&F", "", "Page &P of &N") };
sheet.SetPrintTitles("1:1", null);
using (var pdf = File.Create("sales.pdf"))
    PdfExport.FromWorkbook(book, pdf);
```

`SetHeaderPicture` puts a picture into a header or a footer, with its size, crop and colors. Notes are printed as they are shown or on pages at the end, as `PageSetup.Notes` says. A chart on a sheet of its own has
the page setup of that sheet. `XlsxConverter.ToFile` writes the same pages into one HTML file. A sheet with `IsPrinted` off is left
out of both. That is a word of OpenDocument's: Excel prints every sheet that is visible.

A workbook is measured, shown and printed in the computer's fonts. A program that brings its own names them when it opens
the workbook, `Workbook.Open("book.xlsx", fonts: fonts)`, or sets `Workbook.Fonts` before it shows the workbook; the
README tells how to [give fonts](../README.md#fonts). `XlsxConverter` and `PdfExport.FromXlsx` take them as well.

## Other formats

An `.xls` file holds 65,536 rows and 256 columns and knows less than Excel does today. `CompatibilityIssues` tells before
saving what gets lost, what only later versions see and what looks different. Drawings, notes, controls and charts go into
the file, too: what Excel 97 cannot draw is shown there with the nearest it has, and the original is kept beside it for
later versions. So a SmartArt diagram is a group of shapes for Excel 97, and a diagram again when the file is opened here or
in Excel 2007 and later. An `.xlsb` file is smaller than the same workbook as `.xlsx` and holds the same.

```csharp
book.Save("sales.xlsx");
book.Save("sales.xlsb", "wide open");                   // with a password
book.Save("sales.ods");
var lost = book.CompatibilityIssues().Where(i => i.Loss == CompatibilityLoss.Content).Select(i => i.Problem).ToHashSet();
Console.WriteLine(lost.Contains(CompatibilityProblem.Slicers));   // True
book.Save("sales.xls");
using (var saved = Workbook.Open("sales.xlsb", password: "wide open"))
    Console.WriteLine($"{saved.Format}: {saved.Sheets[0].Formula("E1")} is {saved.Sheets[0]["E1"].Number}");   // Binary: =SUMPRODUCT(B2:B4,C2:C4) is 123.75
using (var saved = Workbook.Open("sales.xls"))
    Console.WriteLine($"{saved.Format}: {saved.Sheets[0].Formula("E1")} is {saved.Sheets[0]["E1"].Number}");   // Excel97: =SUMPRODUCT(B2:B4,C2:C4) is 123.75
```

For a single odd thing, such as a font without a name, a text that is too long or a link to a file with brackets in its name, Excel
refuses a whole workbook. Files of other programs hold such things, and so do Excel's own older ones. Saving in another format puts
them right with as little change as it takes: the text is cut, the sign becomes `_`, the font gets the name of the usual one. The
macro sheets of Excel 4 become plain sheets in an `.xlsx`, as when Excel saves them.

A workbook is also published: `ToWebPage` gives all of it as one web page, `Publish` notes which part (a sheet, a range, a
chart) goes to which file and is written anew with each saving. `SaveThemeScheme` and `ApplyThemeScheme` carry the colors,
fonts and effects of a theme from one workbook to another. A file may say that its theme is the one Excel 2007, 2013 or 2023 began
new workbooks with; Excel then shows that one and does not look at the theme in the file, and so does FreeSlate. Changing the theme
takes the note away.

```csharp
var part = sheet.Publish(PublishedKind.Range, "prices.htm", "A1:C4", title: "Prices");
Console.WriteLine(part.ToHtml().Contains("Copy paper"));   // True
rates.Workbook.ApplyThemeScheme(ThemeScheme.Colors, book.SaveThemeScheme(ThemeScheme.Colors, "House"));
```

## Functions of your own

```csharp
book.RegisterFunction("DOUBLED", call => call[0].Value.Number * 2);
sheet.Enter("F10", "=DOUBLED(21)");
book.Recalculate();
Console.WriteLine(sheet["F10"].Number);                 // 42
```

A formula that calls a function nobody registered keeps the value its file has; without one the function is `#NAME?` to it. A
function may also be awaited, for what a service on the web answers; its cells are `#BUSY!` until then. That, live values,
Python in cells and the functions of macros are in [macros, queries, data models](macros-queries-models.md).

## How it is checked

Everything is measured against Excel itself, on workbooks made for the purpose and on over 4,000 test files of other
projects (LibreOffice, Apache POI, ClosedXML, IronCalc, PhpSpreadsheet and others) in all formats: what the functions
give, what cells show, what editing does to a workbook, how windows and pages look, whether Excel opens what the engine
writes. Of the small tiles 60 workbooks were cut into, in windows at 75, 100, 130 and 200 percent, 97.8 % lie on the pixels
Excel puts them on or are as bright as Excel's within a level of 255 (96.9 % without the latter). `tools/XlsxCheck` holds the checks,
[tests/corpus/xlsx/questions](../tests/corpus/xlsx/questions/README.md) the questions put to Excel and its answers. The
[feature catalog](../catalog/features/xlsx.md) says for every feature what is there and what is not.

Of the 102,516 cases of the public [spreadsheet benchmark](https://github.com/GRID-is/spreadsheet-benchmark), whose
answers come from Excel too, the engine gives 102,515 alike (commit 7b6278e, by its rules, run by ourselves on 25 December
2026). The one left, `SEQUENCE` given a range for its rows, a newer Excel answers as the engine does. At the first run, before
the differences were looked into, it was 102,281.

## What is missing

What a file has of all this is kept in it, unless something else is said.

- Files: signing `.xls` files, writing the formats of Excel 5.0/95 and before. Of `.xls` files the
  drawings of Excel 2 to 4, the programs of Excel 5.0/95 and the history of a shared workbook are not read. Changes of notes
  are not entered into the history of a shared workbook. What `.ods` files lose stands in [their guide](opendocument.md#what-is-lost).
- Calculation: with some data `FORECAST.ETS` finds another season than Excel.
- Cells: data types have one icon for all kinds, and the card of their fields is the program's to show. Before 1960 and
  after 2050 Excel's moon calendars are half a month off the moon; the engine shows the true days, from 1901 to 2101. What
  the Excel of Japan, China, Taiwan and Korea makes of "2026年1月2日" and "R8.1.2" is taken from the specification, not measured.
- The window: texts of less than 8 points, for which Excel takes a bitmap font of Windows, have the letters of their own font.
  Turned texts, the sides of some columns, surfaces and shapes, and the icons of data types may stand a pixel or two off.
- Charts: maps whose borders are not in the file; pictures of cells inside a chart. Labels of the
  newer kinds have no texts, places and sizes of their own, as in Excel. `.ods` files show the newer kinds as pictures.
  Excel may show shapes inside a chart of an `.xls` file up to 5 points off.
- Objects: making the documents of other programs. ActiveX controls that are not Microsoft's own are shown
  by their pictures.
- Pivot tables: what-if analysis on OLAP servers, member properties, the table formats of Excel 2003.
- Services: Microsoft's own (stocks, geography, translation, Copilot, Python) answer only through the program around the
  engine.
