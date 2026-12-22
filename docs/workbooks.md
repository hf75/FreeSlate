# Working with workbooks

FreeSlate opens Excel workbooks, calculates them, shows and prints their sheets, changes them as Excel does and saves
them again. It has no window of its own: this is the engine a spreadsheet application puts its window around. The
guide goes through what such an application needs, in the order it needs it. The samples belong together: each goes on
with the `book` and the `sheet` of the ones before.

Rows and columns count from 0 (`sheet[0, 0]` is A1); most methods also take names of cells and ranges (`"A1"`,
`"B2:D9"`, `"C:C"`, `"2:4"`). What Excel refuses throws an `InvalidOperationException` and leaves the workbook as it was.

- [Opening and saving](#opening-and-saving)
- [Values and formulas](#values-and-formulas)
- [What a user types](#what-a-user-types)
- [Showing a sheet](#showing-a-sheet)
- [Editing](#editing)
- [Formats](#formats)
- [Tables, pivot tables, charts](#tables-pivot-tables-charts)
- [Pages](#pages)
- [Functions of your own, macros, queries](#functions-of-your-own-macros-queries)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Opening and saving

```csharp
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

using var book = Workbook.Create("Sales", "Rates");     // or Workbook.Open("book.xlsx", password: "…")
var sheet = book.Sheets[0];
```

`Workbook.Open` looks at the content of a file, not at its name:

| Files | Read | Written |
|---|---|---|
| `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`, also with a password | yes | yes |
| `.ods` (OpenDocument, LibreOffice) | yes | yes, without a password |
| `.csv` and other texts | yes | sheet by sheet, `SaveCsv` |
| `.xls` (Excel 97 and later) | yes | no |
| `.xlsb` | yes | no |

`book.Save(path)` writes the kind the name asks for. What was not changed stays as it was, byte for byte, and so does
what the engine does not act on: macros, queries, the data model, controls.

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
`Recalculate` only what depends on the cells changed since. All functions of Excel's list are there but `FIELDVALUE` and
the four of the `FORECAST.ETS` family; functions that ask a server or a cube keep the values the file has.
`book.WorksheetFunctions` lists them with their parameters, for a dialog.

## What a user types

`Enter` takes a text as Excel takes it from the keyboard: numbers, dates, percentages, formulas in the user's language,
with the number format such an entry brings along. The language is the workbook's `Culture`. A column nobody gave a width
grows where a number does not fit.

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
that drops down at a cell, and `sheet.Accepts(row, column, value)` tells whether its validation allows a value.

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

`Style` tells the format a cell has, `DisplayFormat` the one it shows, with the looks of tables and conditional formats.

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

var chart = sheet.AddChart(ChartKind.Column, "A1:B4", "J2:P16");
chart.Title = "Prices";
sheet.AddSparklines("I2", "B2:D2", SparklineType.Line);
sheet.AddComment("A2", "Is this price right?", "Ann").Reply("Yes, since May.", "Ben");
```

## Pages

`Workbook.Pages` gives the pages as Excel prints them, `PageRanges` the cells of each page of a sheet.

```csharp
sheet.PageSetup = sheet.PageSetup with { Orientation = PageOrientation.Landscape, Footer = new PageText("&F", "", "Page &P of &N") };
sheet.SetPrintTitles("1:1", null);
using (var pdf = File.Create("sales.pdf"))
    PdfExport.FromWorkbook(book, pdf);

book.Save("sales.xlsx");
XlsxConverter.ToFile("sales.xlsx", "sales.html");       // the same pages in one HTML file
book.Save("sales.ods");
```

## Functions of your own, macros, queries

The engine does not run VBA, Power Query, the data model (DAX), Python or anything that asks a server. Such workbooks
open, show the values they were saved with, and are saved unharmed. The places to add these things later are there:

```csharp
book.RegisterFunction("DOUBLED", call => call[0].Value.Number * 2);
sheet.Enter("F10", "=DOUBLED(21)");
book.Recalculate();
Console.WriteLine(sheet["F10"].Number);                 // 42
```

A formula that calls a function nobody registered keeps its value. `book.ReadPart("/xl/vbaProject.bin")` gives the VBA
project of a file, `CodeName` the names macros use for the workbook and its sheets, `book.PartNames` everything else the
file holds.

## How it is checked

Everything is measured against Excel itself, on workbooks made for the purpose and on 2,231 test files of other
projects (LibreOffice, Apache POI, ClosedXML, IronCalc, PhpSpreadsheet and others): what the functions give, what cells
show, what editing does to a workbook, how windows and pages look. `tools/XlsxCheck` holds the checks,
[tests/corpus/xlsx/questions](../tests/corpus/xlsx/questions/README.md) the questions put to Excel and its answers. The
[feature catalog](../catalog/features/xlsx.md) says for every feature what is there and what is not.

## What is missing

- Saving as `.xlsb` or `.xls`, and reading `.xls` files older than Excel 97.
- On the screen: right-to-left sheets, the page break preview and page layout view, the green marks of the error checks,
  form controls, slicers and timelines, pictures and check boxes in cells, a picture behind the sheet. All of these are
  kept in the file.
- Scenarios, "Consolidate", custom views, own table styles, notes on printed pages.
- Making the newer kinds of charts (waterfall, funnel, treemap, sunburst, histogram, box and whisker, maps). They are
  shown.
- Function names in languages other than English and German.
