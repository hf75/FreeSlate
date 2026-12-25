# FreeSlate

FreeSlate opens, shows, edits and saves PowerPoint, Word and Excel files and reads PDF, without Office. It is a library
for .NET 10, written in C#, for Windows, Linux and macOS, under the [MIT License](LICENSE).

![One slide with charts, gradients, shadows and reflections, drawn by PowerPoint at the left and by FreeSlate at the right](docs/pictures/slide.png)

- **Presentations** (`.pptx`) become a self-contained HTML document with their whole slide show in it, pictures or a
  PDF. Text, shapes and slides can be changed.
- **Word documents** (`.docx`) are laid out into pages by an engine of FreeSlate's own, lines and pages breaking where
  Word breaks them, as HTML, pictures or PDF. They can be written and edited, with tracked changes if wanted.
- **Excel workbooks** (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`) are calculated, shown, printed, changed and saved as
  Excel does it, their macros, queries and data models included.
- **PDF files** are read, as pages to show, as HTML and as text, and their forms can be filled in.

The goal is fidelity, not approximation: every rule the engine follows was measured against PowerPoint, Word and
Excel. The test suite renders each slide with PowerPoint and each page with Word, renders them with FreeSlate and
compares the images; what Excel calculates, shows and does to a workbook is asked of Excel and held against the engine.
Changes are made as Office makes them, and what was not changed is saved as it was.

FreeSlate is the engine for programs that show, convert, fill in, check or edit Office files. The
[presenter](#presenting), the [viewer](#the-viewer) and the [editor](#the-editor) in this repository show what can be
built on it.

## Side by side

Each picture shows one file twice, by Office at the left and by FreeSlate at the right, on one computer with the same
fonts, and nothing is retouched. Above it is PowerPoint's own picture of a slide beside FreeSlate's HTML in Chrome; here
Word's PDF beside FreeSlate's, and Excel's window beside FreeSlate's. The files lie [beside the pictures](docs/pictures).

![A page with two columns, a chart, a formula, a table and text around a circle, laid out by Word at the left and by FreeSlate at the right](docs/pictures/document.png)

![A sheet with colored cells, sparklines, data bars and three charts, shown by Excel at the left and by FreeSlate at the right](docs/pictures/workbook.png)

The arrows in the workbook differ on purpose: FreeSlate draws icons of its own instead of copying Excel's.

## Status

| | |
|---|---|
| PowerPoint features | 146 of 146 features of the [PowerPoint feature catalog](catalog/features/pptx.md) implemented; all 1,653 elements a PPTX file can contain are assigned to a feature |
| Word features | 194 of 194 features of the [Word feature catalog](catalog/features/docx.md) implemented; all 2,093 elements a DOCX file can contain are assigned to a feature |
| Excel features | 279 of 293 features of the [Excel feature catalog](catalog/features/xlsx.md) implemented, 13 in part, 1 kept in the file without being shown; all 2,030 elements an XLSX file can contain are assigned to a feature |
| Fidelity, own test corpus | **98.8 %** over 414 slides in 57 decks built by PowerPoint (94 % of the slides score 95 % or better); **98.4 %** over 61 pages in 29 documents built by Word (97 % of the pages score 95 % or better) |
| Fidelity, other projects' presentations | **97.0 %** over 1,232 slides in 670 decks from LibreOffice, Apache POI, Apache Tika, Open XML SDK and python-pptx (80 % of the slides score 95 % or better) |
| Fidelity, other projects' Word documents | **98.7 %** over 7,035 pages in 3,179 documents from LibreOffice, Apache POI, Apache Tika, Open XML SDK, Open XML PowerTools, pandoc, python-docx and mammoth (95 % of the pages score 95 % or better) |
| Fidelity, workbooks | 1,974 of 1,981 workbooks from LibreOffice, Apache POI, ClosedXML, PhpSpreadsheet and others give Excel's results in every cell, the last digits aside; printed pages score **97.7 %** over 1,184 pages in 178 workbooks, all broken into pages as by Excel; on the screen **90.5 %** of the small tiles 59 workbooks were cut into lie on the pixels Excel puts them on |
| Fidelity, formulas | Excel's answers were given alike, the last digits aside, to 116,650 of 116,896 questions about functions, operators and conversions, and to 102,515 of the 102,516 cases of the public [spreadsheet benchmark](https://github.com/GRID-is/spreadsheet-benchmark) (commit 7b6278e, run by ourselves; 102,281 at the first run, before the differences were looked into) |
| Fidelity, macros and models | Excel's answers were given alike to 69,512 of 71,138 questions about VBA, its dialogs and Excel's objects, to 13,335 of 13,511 about the query language M and to 13,496 of 13,544 about DAX |
| PDF | Import, search, layer controls, form filling and static export. See [measurements and limitations](docs/pdf.md) and the [feature catalog](catalog/features/pdf.json). |

The score of a slide or page is the share of its content pixels that match the Office rendering within a small
tolerance (see [Measuring fidelity](docs/fidelity.md)). Decks of other projects include deliberately broken and exotic
files, which is why their average is lower. What Word pages lose is mostly anti-aliasing: Word prints text with the
fonts' hinting, FreeSlate draws glyph outlines; the lines and glyphs stand where Word puts them.

## What it covers

### Presentations

- **Slides and structure**: masters, layouts, placeholders and their inheritance, themes and theme overrides, color
  mapping, backgrounds, headers and footers, sections, custom shows, hidden slides, speaker notes, comments.
- **Shapes**: all 187 preset geometries, freeforms, connectors, groups, rotation and flips, sketched outlines.
- **Fills and lines**: solid, gradient, pattern and picture fills, dashes, joins, caps, arrowheads, compound lines.
- **Effects**: shadows, glow, soft edges, reflection, blur, effect DAGs, 3D scenes with PowerPoint's cameras and
  lights, bevels and extrusions.
- **Text**: an own layout engine (line breaking, autofit, spacing, tabs, bullets and numbering, vertical and
  right-to-left text, East Asian typography), shaping with HarfBuzz, glyphs drawn as outlines where the browser's
  rendering would differ, embedded fonts (including Embedded OpenType with MicroType Express compression), WordArt
  warps and 3D text, equations (OMML).
- **Pictures and media**: PNG, JPEG, GIF, BMP, WebP, SVG, TIFF, JPEG XR, EMF, EMF+ and WMF (with an own metafile
  player), cropping, recoloring and picture effects, audio, video and online video, 3D models (glTF), ink.
- **Tables**: the built-in table styles (custom ones drawn as PowerPoint draws them), merged cells, borders and
  diagonals.
- **Charts**: bar, column, line, area, pie and doughnut, scatter and bubble, radar, stock and surface charts, their
  3D variants, Office 2016 charts (waterfall, treemap, sunburst, histogram, box and whisker, funnel, maps), data
  labels, trendlines, error bars, data tables, and the Office 2007 chart styles PowerPoint applies to everything a
  chart does not format itself.
- **SmartArt**: the saved drawing, or a SmartArt layout engine for diagrams without one.
- **Slide show**: the player embedded in the document runs transitions (classic, 2010, 2013 and morph),
  entrance, emphasis, exit and motion path animations with their timing and triggers, media playback, hyperlinks,
  action buttons and zoom objects.
- **Editing**: text and its formatting, shapes and text boxes (added, moved, sized, taken away), slides (added,
  duplicated, moved, taken away), each step with undo and redo.

### Word documents

- **Layout**: Word's line layout (line heights, spacing, tabs, justification, hyphenation, East Asian typography and
  kinsoku, right-to-left and vertical text), lists and numbering, styles and their inheritance, document grids,
  compatibility modes of older Word versions.
- **Pages**: sections, columns, page breaks, keep and widow rules, headers and footers, footnotes and endnotes, line
  numbers, page borders, backgrounds and watermarks, vertical alignment.
- **Tables**: autofit and fixed layouts, merged and nested cells, table styles with their conditional formats,
  borders, floating tables, rows split over pages.
- **Objects**: pictures, shapes, text boxes, groups and canvases, WordArt, charts and SmartArt (with the PowerPoint
  renderers), equations, VML shapes, OLE objects, floating objects with all text wrapping modes.
- **Fields and content**: page fields, references, sequences and other fields as Word computes them when it prints,
  content controls and data binding, legacy form fields, imported content (HTML, RTF, text), ruby, emphasis marks.
- **Review**: comments and tracked changes, as Word prints without markup (all changes accepted) or, as an option,
  with markup: changes in their authors' colors, change bars, and comments and formatting changes in balloons beside
  the page.
- **Editing**: text and paragraphs with their formatting and styles, lists, tables, pictures and text boxes, headers and
  footers, footnotes and endnotes, comments, sections and page settings, form fields, citations and bibliographies,
  document properties, labels and envelopes, each step with undo and redo; changes of text and its formatting are
  tracked where wanted.

### Workbooks

- **Files**: Excel's own files, from Excel 2 of 1987 on, OpenDocument spreadsheets and text files are read; `.xlsx` and
  its kinds, `.xlsb`, `.xls`, `.ods` and text files are written. What is not changed stays as it was.
- **Calculation**: Excel's functions with dynamic arrays, `LET` and `LAMBDA`, tables, names, data tables, circular
  references and functions of a program's own; a change calculates only what depends on it.
- **Sheets**: number formats in the user's language (36 languages), cell and table styles, conditional formats,
  sparklines, charts, pictures and shapes, pivot tables with slicers and timelines, controls, notes and comments, pictures,
  check boxes and data types in cells, drawn as a window of a program shows them, in Excel's three views, and as Excel
  prints them, with its page breaks, headers and footers.
- **Editing**: what a user of Excel does, from typing, filling, sorting and filtering to tables, pivot tables, charts
  (with the styles and color schemes of Excel's galleries, and shapes drawn in them), goal seek and scenarios, each step
  with undo and redo; workbooks several people changed are merged with their history.
- **Macros**: VBA runs in an interpreter of its own, with Excel's objects, events and dialogs, breakpoints and single
  steps. A macro reaches nothing outside the workbook that the program around it does not allow.
- **Queries and models**: Power Query's language M, connections and "Refresh All"; data models with measures in DAX,
  cube functions and pivot tables that ask them.

### PDF files

- **Reading**: pages as vector scenes, as self-contained HTML and as text with the place of every glyph, outlines,
  optional layers, form fields, metadata and the revisions saved in a file, by a parser and an interpreter of
  FreeSlate's own.
- **Writing**: static copies of all or some pages in PDF 1.7 or 2.0, with their bookmarks and links or a password where
  wanted.
- **More**: the [guide](docs/pdf.md), and the [ISO 32000 coverage report](docs/pdf-conformance.md), which lists the
  implemented checks, the test evidence and the remaining gaps.

The feature catalogs ([PowerPoint](catalog/features/pptx.md), [Word](catalog/features/docx.md),
[Excel](catalog/features/xlsx.md)) document every feature with the Office behavior that was measured for it.

## Quick start

Requirements: the [.NET 10 SDK](https://dotnet.microsoft.com/download). The presenter and the viewer's *Browser* view
additionally need a web view (WebView2 on Windows).

```sh
git clone https://github.com/hf75/FreeSlate.git
cd FreeSlate
dotnet build FreeSlate.slnx -c Release
```

There is no package yet; a program refers to a project here: to `FreeSlate.Skia` if it makes pictures and PDF files (the
engine comes along), else to `src/FreeSlate/FreeSlate.csproj`.

```sh
dotnet add reference ../FreeSlate/src/FreeSlate.Skia/FreeSlate.Skia.csproj
```

On Linux the program also needs HarfBuzz's native library, which does not come along by itself yet, and Skia needs the
system's `libfontconfig1`, which small container images lack:

```sh
dotnet add package HarfBuzzSharp.NativeAssets.Linux --version 14.2.1.301
```

### Fonts

Slides, pages and sheets look as in Office where the computer has their fonts. For computers without them
[`src/FreeSlate.Editor/Fonts`](src/FreeSlate.Editor/Fonts/README.md) holds free fonts (SIL Open Font License) that two
projects, [open-metric-fonts](https://github.com/open-metric-fonts/open-metric-fonts) and
[Compatifont](https://github.com/compatifont/compatifont), made to the widths of 191 Office families, Aptos, Calibri,
Cambria, Arial and Times New Roman among them. Where an original is missing, its metric twin stands in for it, and lines
and pages break where they do with the original: of 385 documents and decks laid out with the originals and with the
twins alone, 379 have every character in the same place. An original that is there always goes first.

Copy the families you need to where the system keeps its fonts (`~/.local/share/fonts` on Linux), or name a folder:

```csharp
using FreeSlate;
using FreeSlate.Fonts;

// First the folders of installed fonts, which a browser finds by their names, then those whose fonts go into the HTML.
var fonts = new FontLocator(["/usr/share/fonts"], ["fonts"]);
DocxConverter.ToFile("report.docx", "report.html", fonts: fonts);
```

### Converting a presentation

```csharp
using FreeSlate;

// One self-contained HTML file: all slides one below the other, the player for the slide show included.
PptxConverter.ToFile("deck.pptx", "deck.html");

// Or as a string.
string html = PptxConverter.ToHtml("deck.pptx");
```

Options:

```csharp
// Password-protected presentations (agile and standard encryption).
PptxConverter.ToFile("secret.pptx", "secret.html", password: "…");   // throws FreeSlate.Opc.PasswordException when missing or wrong

// Use the fonts embedded in the presentation even where the same family is installed.
PptxConverter.ToFile("deck.pptx", "deck.html", embeddedFontsFirst: true);

// Format chart numbers and dates for another culture (PowerPoint uses the system's regional format).
PptxConverter.ToFile("deck.pptx", "deck.html", culture: new System.Globalization.CultureInfo("en-US"));
```

### Converting a Word document

```csharp
using FreeSlate;

// One self-contained HTML file: all pages one below the other, laid out as Word prints them.
DocxConverter.ToFile("report.docx", "report.html");

// With comments and tracked changes shown as Word prints them with markup.
DocxConverter.ToFile("report.docx", "report-markup.html", markup: true);
```

The options of `PptxConverter` for passwords, fonts and the regional format (`password`, `fonts`, `culture`) work
for Word documents too; the culture also chooses the language of the markup balloons (German or English).

### Pictures and PDF

```csharp
using FreeSlate.Skia;

// The pages drawn by Skia into a PDF: text in its fonts (embedded as subsets), drawings as vectors, pictures lossless
// (JPEGs as they are), the document's title, author, subject and keywords from its properties.
using (var pdf = File.Create("report.pdf"))
    PdfExport.FromDocx("report.docx", pdf);
using (var pdf = File.Create("deck.pdf"))
    PdfExport.FromPptx("deck.pptx", pdf);
// For archiving: PDF/A-2b (XMP metadata, an sRGB output intent).
using (var pdf = File.Create("report-archive.pdf"))
    PdfExport.FromDocx("report.docx", pdf, archive: true);
// A slide or a page as a picture, here at twice its size.
File.WriteAllBytes("slide-1.png", SkiaScene.Png(PptxConverter.ToScenes("deck.pptx")[0], scale: 2));
```

`FreeSlate.Skia` draws what the converters lay out (`DocxConverter.ToScenes`, `PptxConverter.ToScenes`: one scene of
typed items per page or slide) on any Skia canvas (`SkiaScene.Draw`), as PNG (`SkiaScene.Png`) or as PDF
(`SkiaScene.Pdf`). The PDF is not tagged: SkiaSharp hands Skia no structure tree.

### Editing and saving Word documents

```csharp
using FreeSlate;
using FreeSlate.Docx;

using var document = WordDocument.Open("report.docx");
// Paragraphs by id; a place is an offset in a paragraph's text (a tab, a break or a field counts as one character).
var first = document.Blocks.OfType<ParagraphBlock>().First();
document.Insert(first.Id, 0, "Draft: ");
var second = document.Split(first.Id, 7);   // as Enter splits it
document.Join(first.Id);                    // as Delete at its end joins it with the next
document.Format(first.Id, 0, 5, new TextFormatting { Bold = true, Size = 14 });
document.Format(first.Id, new ParagraphFormatting { Alignment = "center", After = 6 });
document.Undo();                            // and Redo
document.Author = "Reviewer";               // from now on tracked changes (w:ins, w:del, w:rPrChange)
document.Delete(first.Id, 0, 7);
document.Save("report-edited.docx");        // the changed paragraphs written anew, every other byte as it was
```

`WordDocument` replaces text where the document has it as text, in the format of the text before it, splits, joins
and removes paragraphs, gives text and paragraphs direct formatting as Word's buttons do, and undoes and redoes each
change; paragraphs keep their ids through changes. A change is made in the XML of the paragraphs it touches, which are
read again on their own (the numbers of the lists after them worked out anew) and laid out again from the page
before; saving writes each changed paragraph into the XML it was read from and leaves the rest of the package as it
was. With an `Author` set, changes are tracked changes as Word's Track Changes makes them (what the author inserted and
deletes again goes away outright); `WordDocument.Open(path, markup: true)` reads a document with its markup, as Word
shows all markup. The pages it lays out (`Scenes`) know where each character stands
(`PlacesItem`), which `FreeSlate.Skia.TextPlaces` turns into hit tests, cursors and selections.

What Word's ribbon does beyond text has calls of its own: lists, tables, pictures and their captions, headers and
footers, notes, comments, sections, page settings, styles, form fields, citations, properties, labels and envelopes.

```csharp
using FreeSlate.Editing;

document.Author = null;                                         // no longer tracked: the rows of a table cannot be
var title = first.Id;
document.Insert(document.Header(title), 0, "Annual report");    // the header its page shows, made where there is none
var cells = document.InsertBlocks(title, document.TableMarkup(title, columns: 3, rows: 4));   // the paragraphs of its cells
document.Insert(cells[0], 0, "Station");
var table = document.TableOf(cells[0])!.Value;
document.AddRows(table, at: 4, count: 2, like: 3);              // two more at the end, like the last one
// Notes and comments take their text as Word writes it, as runs of WordprocessingML.
document.InsertNote(title, 5, "<w:r><w:t>Counted by the docks.</w:t></w:r>");
document.AddComment(new TextPlace(title, 0), new TextPlace(title, 5), "<w:r><w:t>By month as well?</w:t></w:r>", "Reviewer");
foreach (var change in document.Revisions())
    Console.WriteLine($"{change.Kind} by {change.Author}: {change.Text}");   // Deletion by Reviewer: Draft:
document.AcceptRevisions();                                     // or RejectRevisions, some of them or an author's
```

A section (a heading and what follows it up to the next heading of its level or above) can keep other versions of its
text and notes for planning it. They stay in the file, in an extension of the format's own kind (markup compatibility,
ISO/IEC 29500-3) that Word neither shows nor keeps: Word drops them when it saves the file, and everything only they
refer to with them.

```csharp
var heading = document.HeadingOf(first.Id)!.Value;
var draft = document.AddVersion(heading, "Second draft", previousName: "First draft");   // goes on from the text in place
document.AddPlanningNote(heading, "This section still needs an example.", "Reviewer");
var older = document.Versions(heading).First(v => !v.Current);
document.ShowVersion(heading, older.Id);                  // one change: the other text in place, this one kept beside it
using (var view = document.OpenVersion(heading, draft))   // a look at it without putting it in place
    view.Scenes();
document.MoveSection(heading);                            // with what it keeps, here to the end of the body
document.SaveWithoutPlans("report-to-send.docx");         // a copy without versions and notes, or anything only they use
```

### Editing and saving presentations

```csharp
using FreeSlate;

using var deck = PresentationDocument.Open("deck.pptx");
// Slides by id, their text bodies (shapes, groups, table cells) and paragraphs by id; a place is an offset in a
// paragraph's text (a line break, a field or an equation counts as one character).
var title = deck.Slides[0].Bodies[0].Paragraphs[0];
deck.Insert(title, 0, "Draft: ");
var second = deck.Split(title, 7);      // as Enter splits it
deck.Join(title);                       // as Delete at its end joins it with the next
deck.Format(title, 0, 5, new TextFormatting { Bold = true, Color = "C00000" });
deck.Format(title, new ParagraphFormatting { Alignment = "center", Before = 6 });
var slide = deck.Slides[0].Id;          // shapes by their ids on a slide, places in points
var box = deck.AddTextBox(slide, 40, 40, 240, 30, "Note");
deck.PlaceShape(slide, box, 60, 50, 240, 30);
deck.DeleteShape(slide, deck.Shapes(slide)[0].Id);   // with what animates it
var copy = deck.DuplicateSlide(slide);  // slides by their ids: duplicated, added from a layout, moved, taken away
deck.AddSlide(1, deck.Layouts[1].Part);
deck.MoveSlide(copy, 0);
deck.DeleteSlide(slide);
deck.Undo();                            // and Redo
deck.Save("deck-edited.pptx");          // the changed paragraphs written anew, every other byte as it was
```

`PresentationDocument` changes the text of slides as PowerPoint does (new text in the format of the text before it,
a split paragraph's halves with its properties, a joined one with the first's, text that shrinks to fit its shape and
shapes that grow to their text fitted anew), gives text and paragraphs direct
formatting as PowerPoint's buttons do, moves and sizes shapes (a placeholder takes its place from its layout until then,
a group scales its shapes), takes shapes away with their animations and adds text boxes, duplicates slides (with copies
of their notes, charts and diagrams), adds them from layouts, moves them and takes them away (with their sections,
custom shows and the links to them), undoes and redoes each change, and keeps the paragraphs' ids. A change is made in the XML of its slide, which is read and drawn again; the slides it draws
(`Scenes`) know where each character stands, as Word documents' pages do.

### Working with workbooks

```csharp
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;

using var book = Workbook.Create("Sales");              // or Workbook.Open("book.xlsx")
var sheet = book.Sheets[0];
sheet.PasteText("A1", "Item\tPrice\tCount\nInk\t7.25\t3\nPens\t1.2\t40");
sheet.AddTable("A1:C3", "Sales");
sheet.Enter("D1", "Total");                             // as typed beside the table: it grows by a column,
sheet.Enter("D2", "=[@Price]*[@Count]");                // and the formula fills it
sheet.Enter("F1", "=SUM(Sales[Total])");
book.Recalculate();
Console.WriteLine(sheet.Text("F1"));                    // 69.75

book.History.Begin("Sort");
sheet.Sort("A2:D3", new SortField(1));                  // by the price, without the headings
Console.WriteLine(sheet.Text("A2"));                    // Pens
book.History.Undo();

var window = new SheetWindow(sheet, 800, 400);          // the sheet as a program shows it
File.WriteAllBytes("window.png", SkiaScene.Png(window.Paint()));
using (var pdf = File.Create("sales.pdf"))
    PdfExport.FromWorkbook(book, pdf);                  // the pages Excel prints
book.Save("sales.xlsx");
```

What a call does to a workbook is what Excel does for the same command, refusals included. The guide [Working with
workbooks](docs/workbooks.md) goes through what a spreadsheet program needs, from typing to pivot tables, and tells what
is missing. [Macros, queries, data models](docs/macros-queries-models.md) does the same for what runs in a workbook:

```csharp
book.AddMacros().Add(FreeSlate.Vba.VbaModuleKind.Standard, "Module1", """
    Function Greeting() As String
        Range("A1").Font.Bold = True
        Greeting = Application.Name & ": " & ActiveSheet.UsedRange.Address
    End Function
    """);
Console.WriteLine(book.Macros!.Run("Greeting").ToText());         // Microsoft Excel: $A$1:$F$3
```

### Reading PDF files

```csharp
using FreeSlate;
using FreeSlate.Skia;

using var input = PdfDocument.Open("input.pdf");
Console.WriteLine($"{input.PageCount} pages, PDF {input.Version}");
var sheetOne = input.ReadPage(1);
Console.WriteLine(sheetOne.Text);
File.WriteAllBytes("first.png", SkiaScene.Png(sheetOne.Scene));
PdfConverter.ToFile("input.pdf", "input.html");                   // all pages in one self-contained HTML document
```

[PDF in FreeSlate](docs/pdf.md) goes on from there to forms, signatures, attachments and static copies.

### Editing as a word processor does

```csharp
using FreeSlate;
using FreeSlate.Editing;

using var document = WordDocument.Open("report.docx");      // or PresentationDocument.Open("deck.pptx")
var session = new EditSession(document);
session.Place(new TextPlace(paragraph, 0));                  // where a click put the cursor (a place its pages show)
session.Type("Hello ");                                      // in place of the selection; line feeds split paragraphs
session.Backspace();                                         // and Delete: at a paragraph's edge it joins
session.Enter();
session.LineBreak();                                         // Shift+Enter
session.Place(new TextPlace(paragraph, 5), extend: true);    // a selection, over paragraphs too
session.Format(new TextFormatting { Bold = true });          // no selection: the word around the cursor, else what is typed next
var copied = session.Selected;                               // the selection as plain text
session.SelectAll();
session.Paste(copied);                                       // in place of the selection
session.Undo();                                              // one handling at a time, typing on counts as one
session.Save("report-edited.docx");
```

`EditSession` is an editor's work without its surface, over either kind of document (`IEditableDocument`): the cursor
and the selection as places in the text, typing, Backspace, Delete, Enter, line breaks and formats as a word
processor's keys do them, each handling one step to undo and redo, however many changes of the document it took.
Formatting without a selection does what Word's and PowerPoint's buttons do: it formats the word the cursor stands in,
else the text typed next there until the cursor moves. A selection reaches over a Word document's tables; deleting it or
typing over it treats the paragraphs' marks as Word and PowerPoint do (Word keeps a paragraph the deletion begins inside
apart from the one it ends in, PowerPoint joins them) and takes the tables it covers whole away. A handling the document
cannot make (within a field's result, a table of contents, an object, text that is not the body's, a selection that
ends inside a table it begins outside) throws `NotSupportedException` and leaves the document as it was.

After a change, `Scenes()` lays out and draws again only the pages it changed, also in documents of thousands of pages
(a keystroke on page 4 000 of 5 000 within a frame). Where a change moves everything after it on (a paragraph one line
longer), it lays out the next few pages and leaves the rest as they were (`LayingOut`); `LayOut()` lays them out bit by
bit, about 10 ms at a time, as an editor does while it waits for input. A Word document lays out its first pages so when it
opens, the rest
following, and draws its pages when they are asked for: `Scenes()` gives a page not drawn yet as a scene of its size
without items (`Drawn` false), `Scene(page)` draws it:

```csharp
session.Type("x");
var pages = document.Scenes();                               // the pages the change touched, at once
while (document.LayingOut)
    document.LayOut();                                       // the rest, about 10 ms at a time
var shown = document.Scene(3);                               // page 4 drawn, as it comes into view
```

### The HTML document

- `deck.html` shows all slides one below the other; `deck.html#slide-3` shows a single slide at its original size.
  `report.html` shows all pages one below the other; `report.html#page-3` shows a single page, and printing it
  prints every page on its own paper size.
- The play button or F5 starts the slide show full screen, Shift+F5 from the current slide, Alt+F5 (or V during the
  show) opens the presenter view with the next slide, the speaker notes and a timer. The keys work as in PowerPoint:
  arrow keys, space, Enter, Page Up/Down, Home/End, N/P, a slide number and Enter, B/W for a black or white screen,
  Escape to end the show.
- Fonts the browser cannot find by name — fonts embedded in the presentation and Office cloud fonts such as Aptos —
  are embedded into the HTML.
- Slides are SVG and positioned HTML: text stays selectable and searchable.

### Presenting

```sh
dotnet run --project src/FreeSlate.Presenter -- deck.pptx
```

The presenter is a small [Avalonia](https://avaloniaui.net/) app that converts a presentation and shows it in the
platform's web view; *Präsentation starten* runs the slide show full screen (the presenter's interface is German
for now). In Visual Studio, open `FreeSlate.slnx` rather than the presenter's project file, so that the presenter
always runs against the current engine.

### The viewer

```sh
dotnet run --project src/FreeSlate.Viewer -- report.docx
```

The viewer opens Word documents, presentations and PDF files (its interface is German too) and draws their pages with
Skia; *Browser* shows FreeSlate's HTML in the platform's web view instead. It zooms (automatic, page width, whole page,
50 to 200 %), jumps to a page, follows links (to bookmarks of the document or to the web), shows a document with its
markup, prints it, saves it as PDF (or PDF/A for archiving) or HTML, and loads it again when it is saved elsewhere (F5
does too). A document that cannot be converted shows the whole exception.

Text of documents and slides is edited where one clicks: typing, Backspace, Delete, Enter, Shift+Enter, selecting by
dragging, with Shift and the arrow keys or with Ctrl+A (the status bar names the paragraph and the place), Ctrl+B, I and U
for bold, italic and underline, Ctrl+C, X and V to copy, cut and paste text, Ctrl+Z and Ctrl+Y to undo and redo, Ctrl+S to
save. Only the pages a change touches are drawn again.

On Windows with Word installed, *Word daneben* puts Word's own pages beside FreeSlate's, *Word überblendet* lays them over
FreeSlate's with a slider between the two, and *Unterschiede* shows where the two differ: Word prints the document to PDF
through COM, as the fidelity tool renders its references, and Windows rasterizes the pages.

For PDF files, *PDF-Optionen* holds the outlines, layers and values of form fields, and Ctrl+F searches the text. Under
*Dokument* a saved revision can be checked or saved as an exact copy (earlier versions can expose deleted data), and *PDF
prüfen* runs diagnostics. Static copies are saved as PDF 1.7 or 2.0, *mit Lesezeichen und internen Links* with their local
navigation rebuilt.

### The editor

```sh
dotnet run --project src/FreeSlate.Editor.Desktop
```

The editor is a word processor thought anew, without menus or ribbons, and the largest program built on the engine so far. Text
is given meanings and a tone instead of fonts and sizes, a paragraph is dragged along one line from title to margin note,
and what can be done with text, a picture or a table stands on a ring of signs that opens where one works. Its documents
are Word documents that look alike in Word. It opens on an empty sheet to type on at once; it opens no files yet and has
no command of its own for saving one.

It has its own window frame (the window keeps the platform's behaviour, Windows' snap layouts for instance), one light
theme, German and English. The window's buttons fade away while the pointer is elsewhere; one of them, or F11, goes to full
screen, where the top edge of the screen brings the buttons back and F11 or Escape leave. `--language en` overrides the
language for one run; otherwise it follows the system until the user chooses. Its themes and languages are resource
dictionaries (`Themes/`, `Localization/`), a new one is a copy with other values.

With an Anthropic API key in `ANTHROPIC_API_KEY`, Claude works at the ring: type a wish while the ring shows (or press
Ctrl+Space), and Claude writes into the document where the ring was opened, live, with nearly everything the engine can put
into a Word document (tables, charts Word can edit, SmartArt, formulas, vector graphics, notes, citations, forms), sets up the
pages, reviews with tracked changes and comments, changes pictures and the tone as the ring does, or answers on a card. What
Claude does not change stays; the ring's middle keeps or takes back what it did. Asked to save, it writes the document as
`.docx` into the folder `FreeSlate` in the user's own folder, with the fonts the computer lacks embedded. So far this works
with `dotnet run`: Anthropic's SDK serializes by reflection, which the ahead-of-time compiled build does not have.

Published, the editor is ahead-of-time compiled: `dotnet publish src/FreeSlate.Editor.Desktop -c
Release -r win-x64` gives a native program, `dotnet publish src/FreeSlate.Editor.Browser -c Release` a page (it needs
the workload `wasm-tools`; the solution leaves the browser's project out of its build for that reason). So far it has
run on Windows and in Chromium.

## How it works

FreeSlate reads the package (ZIP, encryption, markup compatibility), resolves what the file says into what it means, and
lays it out as scenes: one per slide, page or window, made of glyph runs, paths, pictures and effects. Two backends draw
the scenes, one as HTML with SVG, the other with Skia as pictures and PDF.

- **Slides**: every shape gets its properties through slide, layout and master, its geometry from the preset definitions,
  its text from FreeSlate's own text engine, glyph by glyph. Charts, tables, SmartArt, metafiles, equations and 3D scenes
  have renderers of their own. A JavaScript player embedded in the HTML runs the slide show.
- **Word documents**: an engine of its own sets paragraphs into lines and lines into pages by Word's rules. After a change
  it lays out and draws again only what the change moved, also in documents of thousands of pages.
- **Workbooks** are held rather than converted: cells, formulas and what depends on what, so that a change calculates only
  what it reaches. Windows and printed pages are drawn from them; VBA, M and DAX run in interpreters of their own.
- **PDF files** go through a parser and an interpreter of their own into the same scenes.

Everything is implemented in this repository, from the decoders of Embedded OpenType, JPEG XR and TIFF to the EMF
player, the chart engine, the SmartArt layout engine and the glTF renderer. The engine uses
[HarfBuzzSharp](https://github.com/mono/SkiaSharp) for text shaping,
[Bouncy Castle](https://www.nuget.org/packages/BouncyCastle.Cryptography/2.7.0) for PDF signature algorithms and
[ZXing.Net](https://www.nuget.org/packages/ZXing.Net/0.16.11) for XFA barcode encoding.
Some barcode tables use data from [Zint](src/FreeSlate/Pdf/Zint-NOTICE.txt).
The edition checker uses a [derived Arlington PDF object model](src/FreeSlate/Pdf/Arlington-NOTICE.txt)
and an offline snapshot of the [Adobe PDF names list](https://github.com/adobe/pdf-names-list).

More in [docs/architecture.md](docs/architecture.md).

## Measuring fidelity

```sh
dotnet run --project tools/Fidelity -c Release -- run generated
```

The Fidelity tool converts the decks of the test corpus, takes a screenshot of every slide with headless Chrome or
Edge and compares it with PowerPoint's rendering of the same slide, which is committed to the repository. Word
documents (`run docx/generated`) are printed to PDF by the browser and compared page by page with what Word prints.
The report (`artifacts/fidelity/report.html`) shows the reference, FreeSlate's rendering and a difference image for
every slide and page. On Windows with Office installed the tool also builds the test decks and documents through
PowerPoint and Word and renders the references; `--skia` measures the Skia backend instead of the browser.

More in [docs/fidelity.md](docs/fidelity.md).

## Repository layout

| Path | Content |
|---|---|
| `FreeSlate.slnx` | the solution: engine, Skia backend, presenter, viewer and editor |
| `src/FreeSlate/` | the engine: reads, lays out, calculates, draws, changes and saves files |
| `src/FreeSlate.Skia/` | the Skia backend: pages and slides drawn from their scenes, PNG and PDF |
| `src/FreeSlate.Presenter/` | the presenter app (Avalonia) |
| `src/FreeSlate.Viewer/` | the viewer app for Word documents, presentations and PDF files (Avalonia) |
| `src/FreeSlate.Editor/` | the editor: its writing surface, ring, themes, languages and fonts (Avalonia) |
| `src/FreeSlate.Editor.Desktop/`, `src/FreeSlate.Editor.Browser/` | the editor's starts on the desktop and in the browser |
| `tools/Fidelity/` | builds the test decks through PowerPoint, renders references, measures fidelity |
| `tools/SpecTools/` | downloads the specifications, builds the format catalog, checks the feature catalog |
| `tools/XlsxCheck/` | asks Excel what it calculates, shows and does, and holds the engine against its answers |
| `tools/PdfCheck/`, `tools/PdfViewerCheck/` | checks of the PDF reader and of the viewer's PDF part |
| `tools/PdfScriptCheck/`, `tools/PdfScriptWorker/`, `src/FreeSlate.Pdf.Scripting/` | an optional, isolated [test host for scripts in PDF files](docs/pdf-script-adapter.md) |
| `tools/SmartArtDecks/` | scripts that build SmartArt probe decks through PowerPoint |
| `catalog/format/` | format catalog: every element, attribute and type of PPTX, DOCX and XLSX, linked to the specification |
| `catalog/features/` | feature catalog: curated features with priority, difficulty, strategy, status and the measured behavior of Office |
| `catalog/spec/` | section index of ECMA-376 and the Microsoft Open Specifications |
| `spec/ms-xsd/` | Office extension schemas (a14, p14, c14, cx, …) extracted from the Microsoft Open Specifications |
| `tests/corpus/pptx/generated/` | the test decks, built by PowerPoint through `Fidelity generate` |
| `tests/corpus/docx/generated/` | the test documents, built by Word through `Fidelity generate docx` |
| `tests/corpus/xlsx/` | questions to Excel with its answers, and workbooks printed and shown by Excel |
| `docs/pictures/` | the pictures of this page and the files they show |
| `tests/fidelity/reference/` | PowerPoint's renderings of the test decks and Word's of the test documents, one PNG per slide or page |

The specification sources (`spec/downloads/`, `spec/ecma-376/`) and the other projects' test decks and documents are
downloaded on demand and stay out of git.

## Known limitations

- Slides and pages look like Office's where the fonts they use are available: installed, embedded in the document,
  or in Office's cloud font cache. Elsewhere metric twins keep the lines and pages, in letters of slightly other shapes
  (see [Fonts](#fonts)); text in a font without a twin is set in a substitute with different metrics.
- Workbooks, and the labels of charts in pictures and PDF files, are set in installed fonts only, not yet in those given
  as `fonts`.
- Everything is measured on Windows and against Office for Windows (Microsoft 365); other versions differ in details.
- Word documents are laid out as pages, as Word prints them; FreeSlate does not reflow them to the window.
- A few rare cases still differ visibly, among them pies whose outside labels make PowerPoint shrink them, the axis
  intervals of some radar charts, text on circular WordArt paths, ActiveX controls, modern oblique 3D cameras with a
  rotation of their own, effects given to a group of shapes as a whole, and some of the places where Word divides a word at
  a line's end. The feature catalogs list the known deviations per feature.
- On slides, editing changes text, paragraphs and their formatting, shapes and slides. Not edited yet: masters and
  layouts, the text of charts and SmartArt, notes, comments, the rows and columns of tables, pictures, bullets and
  animations.
- In Word documents, what fields compute is not typed into; page numbers and references are worked out anew, but not which
  headings a table of contents lists. Charts and SmartArt are put in and taken out as a whole, and changes to the rows and
  columns of a table are not tracked.
- Workbooks: Python in Excel and functions that ask Microsoft's services keep their values unless the program around the
  engine answers them; workbooks are not signed. The guides list what else is missing:
  [workbooks](docs/workbooks.md#what-is-missing),
  [macros, queries, data models](docs/macros-queries-models.md#what-is-missing).
- The viewer edits to try the editing out; it is not meant as an editor. The presenter shows presentations and does
  not edit them.

## Contributing

Issues and pull requests are welcome. The guiding rule of the project: behavior is measured against PowerPoint, Word
and Excel, not guessed. A change that alters the rendering comes with the measurement behind it (a probe deck or document,
COM values or reference images) and keeps the fidelity of the test corpus (`Fidelity run generated`, `Fidelity run
docx/generated`) at least where it was; the measured behavior goes into the feature catalog
(`catalog/features/pptx.yaml`, `docx.yaml` or `xlsx.yaml`, then `dotnet run --project tools/SpecTools -- features`).

## License

FreeSlate is released under the [MIT License](LICENSE).

The preset shape and text warp definitions in `src/FreeSlate/Resources/` are part of ECMA-376 (© Ecma International)
and included under Ecma's copyright policy; see [NOTICE](src/FreeSlate/Resources/NOTICE.md). The schemas in
`spec/ms-xsd/` are extracted from the Microsoft Open Specifications. PowerPoint, Word, Excel and Office are trademarks
of Microsoft; FreeSlate is not affiliated with Microsoft. The fonts in `src/FreeSlate.Editor/Fonts/` are under the SIL Open
Font License, each folder with its copy.
