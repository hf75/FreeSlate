# FreeSlate

**An engine for Office files, to build your own programs on.** FreeSlate is a .NET library that reads, lays out, draws,
calculates, changes and saves the files of PowerPoint, Word, Excel and LibreOffice (OpenDocument), and PDF files. It is
written in C# for .NET 10, runs on Windows, Linux and macOS without Office, and is free under the [MIT License](LICENSE).

It is not an office suite. There is no program here like Word, Excel or PowerPoint that you install and work in; FreeSlate
is the part such a program has under its windows. You build the editor, the viewer, the converter or the service, with the
look and the commands you want, and the engine does what has to be done with the file.

![One slide with charts, gradients, shadows and reflections, drawn by PowerPoint at the left and by FreeSlate at the right](docs/pictures/slide.png)

*One slide, drawn by PowerPoint (left) and by the engine (right).*

## What you can build with it

- **An editor of your own**, for texts, slides or sheets. The engine holds the file, keeps the cursor and the selection,
  carries out what is typed and chosen as Office does, undoes and redoes it, and draws what has changed.
- **A viewer**, on the desktop or in the browser: pages, sheets, slides with their slide show.
- **A converter or a service** that makes HTML, pictures or PDF files, with no Office on the server.
- **A PDF program**, to arrange pages, change what stands on them, comment, fill in, sign and black out, or to turn PDF files
  into Word documents, workbooks and presentations.
- **A program without any window**, which fills in templates and forms, builds workbooks and calculates them, runs macros
  and queries without Excel, or goes through tracked changes.

| The engine | Your program |
|---|---|
| reads and saves the files; what was not changed stays as it was | chooses the files, asks for passwords |
| lays out pages, slides and sheets and draws them, as HTML, PNG or PDF or onto a Skia canvas | shows them in its window or hands them on |
| knows where every character and every cell stands | takes clicks and keys and calls the engine |
| changes text, shapes, cells, tables and charts as Office does, with undo and redo | offers the commands, as buttons, menus, shortcuts or not at all |
| calculates formulas, runs macros and queries | decides what these may reach outside the file |

Three small [sample programs](#sample-programs) in the repository show the engine at work. They are examples, not products.

## The files it knows

- **Presentations** (`.pptx`) become a self-contained HTML document with their whole slide show in it, pictures or a
  PDF. They can be made and changed: slides, text, shapes, pictures, tables, charts, SmartArt, transitions and animations.
- **Word documents** (`.docx`) are laid out into pages, lines and pages breaking where Word breaks them, as HTML,
  pictures or PDF. They can be made and changed, with tracked changes if wanted.
- **Excel workbooks** (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`) are calculated, drawn as Excel shows and prints them,
  changed and saved as Excel does it, their macros, queries and data models included.
- **OpenDocument files**, which LibreOffice writes (texts `.odt`, spreadsheets `.ods`, presentations `.odp`, drawings `.odg`,
  databases `.odb` and the rest of the family), open and save through the same calls and can do the same. Opening one
  format and saving the other converts between them.
- **PDF files** are shown as pages, HTML and text, changed and saved: their pages, the text and the pictures on them, comments,
  links, bookmarks and forms. They can be joined and split, blacked out, compared and signed, scans become searchable, and
  Word documents, workbooks and presentations can be made of them.

The goal is fidelity, not approximation: every rule the engine follows was measured against PowerPoint, Word and
Excel. The test suite renders each slide with PowerPoint and each page with Word, renders them with FreeSlate and
compares the images; what Excel calculates, shows and does to a workbook is asked of Excel and held against the engine.
Changes are made as Office makes them, and what was not changed is saved as it was.

## Side by side

Each picture shows one file twice, drawn by Office at the left and by the engine at the right, on one computer with the
same fonts, and nothing is retouched. Above it is PowerPoint's own picture of a slide beside FreeSlate's HTML in Chrome;
here it is Word's PDF beside FreeSlate's, and a sheet in Excel's window beside the picture the engine draws of it, for a
program to show in a window of its own. The files lie [beside the pictures](docs/pictures).

![A page with two columns, a chart, a formula, a table and text around a circle, laid out by Word at the left and by FreeSlate at the right](docs/pictures/document.png)

![A sheet with colored cells, sparklines, data bars and three charts, shown by Excel at the left and by FreeSlate at the right](docs/pictures/workbook.png)

The arrows in the workbook differ on purpose: FreeSlate draws icons of its own instead of copying Excel's.

## Status

| | |
|---|---|
| Presentations | 146 of 146 features of the [PowerPoint feature catalog](catalog/features/pptx.md) implemented; all 1,653 elements a PPTX file can contain are assigned to a feature |
| Word documents | 194 of 194 features of the [Word feature catalog](catalog/features/docx.md) implemented; all 2,093 elements a DOCX file can contain are assigned to a feature |
| Workbooks | 285 of 293 features of the [Excel feature catalog](catalog/features/xlsx.md) implemented, 7 in part, 1 kept in the file without being shown; all 2,030 elements an XLSX file can contain are assigned to a feature |
| OpenDocument | texts, spreadsheets, presentations, drawings, databases, charts, pictures and formulas, read and written; 86 of 88 features of the [OpenDocument feature catalog](catalog/features/odf.md) implemented, 2 in part; all 605 elements of OpenDocument 1.3 are assigned to a feature |
| Fidelity, own test corpus | **98.9 %** over 414 slides in 57 decks built by PowerPoint (94 % of the slides score 95 % or better); **98.6 %** over 61 pages in 29 documents built by Word (98 % of the pages score 95 % or better) |
| Fidelity, other projects' presentations | **97.4 %** over 1,232 slides in 670 decks from LibreOffice, Apache POI, Apache Tika, Open XML SDK and python-pptx (84 % of the slides score 95 % or better) |
| Fidelity, other projects' Word documents | **98.7 %** over 7,035 pages in 3,179 documents from LibreOffice, Apache POI, Apache Tika, Open XML SDK, Open XML PowerTools, pandoc, python-docx and mammoth (95 % of the pages score 95 % or better) |
| Fidelity, workbooks | 1,974 of 1,981 workbooks from LibreOffice, Apache POI, ClosedXML, PhpSpreadsheet and others give Excel's results in every cell, the last digits aside; printed pages score **97.7 %** over 1,288 pages in 196 workbooks, all broken into pages as by Excel; on the screen **97.8 %** of the small tiles 60 workbooks were cut into lie on the pixels Excel puts them on or are as bright as Excel's within a level of 255 |
| Fidelity, OpenDocument files | held against LibreOffice's print of files of LibreOffice, Apache Tika, pandoc, the ODF Toolkit and others: 4,265 of 4,309 files have as many pages; **89 %** of the words of 1,984 texts, presentations and drawings that print with the same fonts in both, and **94 %** of those of 1,262 spreadsheets, stand within two points of their place there |
| Fidelity, formulas | Excel's answers were given alike, the last digits aside, to 116,650 of 116,896 questions about functions, operators and conversions, and to 102,515 of the 102,516 cases of the public [spreadsheet benchmark](https://github.com/GRID-is/spreadsheet-benchmark) (commit 7b6278e, run by ourselves; 102,281 at the first run, before the differences were looked into) |
| Fidelity, macros and models | Excel's answers were given alike to 83,778 of 84,686 questions about VBA, its dialogs, Excel's objects and its macros of old, to 13,476 of 13,645 about the query language M and to 13,496 of 13,544 about DAX |
| PDF | Reading, drawing, checking and signing; [editing](docs/pdf-editing.md) of pages, text, pictures, comments, links and forms, blacking out, text recognition, comparison; [conversion to Word, Excel and PowerPoint](docs/pdf-conversion.md). See [measurements and limitations](docs/pdf.md) and the [feature catalog](catalog/features/pdf.json) |

The score of a slide or page is the share of its content pixels that match the Office rendering within a small
tolerance (see [Measuring fidelity](docs/fidelity.md)). Decks of other projects include deliberately broken and exotic
files, which is why their average is lower. What Word pages lose is mostly anti-aliasing: Word prints text with the
fonts' hinting, FreeSlate draws glyph outlines; the lines and glyphs stand where Word puts them.

## What the engine covers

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
  player), cropping, recoloring and picture effects, audio, video and online video, 3D models (glTF) that can be added
  and turned, ink.
- **Tables**: the built-in table styles (custom ones drawn as PowerPoint draws them), merged cells, borders and
  diagonals.
- **Charts**: bar, column, line, area, pie and doughnut, scatter and bubble, radar, stock and surface charts, their
  3D variants, Office 2016 charts (waterfall, treemap, sunburst, histogram, box and whisker, funnel, maps), data
  labels, trendlines, error bars, data tables, and the Office 2007 chart styles PowerPoint applies to everything a
  chart does not format itself.
- **SmartArt**: the saved drawing, or a SmartArt layout engine for diagrams without one.
- **Slide show**: the player embedded in the HTML runs transitions (classic, 2010, 2013 and morph),
  entrance, emphasis, exit and motion path animations with their timing and triggers, media playback, hyperlinks,
  action buttons and zoom objects.
- **Changes**: new presentations, slides with their backgrounds, sections, footers, notes and comments, masters, layouts and
  themes, text with bullets, links and WordArt, shapes, connectors and groups, pictures, films and sounds, embedded files,
  tables, charts, SmartArt, cells and charts of workbooks, transitions, animations and custom shows, each step with undo and
  redo ([guide](docs/presentations.md)).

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
- **Changes**: text and paragraphs with their formatting and styles, lists, tables, pictures and text boxes, headers and
  footers, footnotes and endnotes, comments, sections and page settings, form fields, citations and bibliographies,
  document properties, labels and envelopes, each step with undo and redo; changes of text and its formatting are
  tracked where wanted.

### Workbooks

- **Files**: Excel's own files, from Excel 2 of 1987 on, OpenDocument spreadsheets and databases and text files are read;
  `.xlsx` and its kinds, `.xlsb`, `.xls`, `.ods`, `.odb` and text files are written. What is not changed stays as it was.
- **Calculation**: Excel's functions with dynamic arrays, `LET` and `LAMBDA`, tables, names, data tables, circular
  references and functions of a program's own; a change calculates only what depends on it.
- **Sheets**: number formats in the user's language (36 languages), cell and table styles, conditional formats,
  sparklines, charts, SmartArt, pictures and shapes, pivot tables with slicers and timelines, controls, notes and comments, pictures,
  check boxes and data types in cells, drawn for a program's window, in Excel's three views, and as Excel prints them,
  with its page breaks, headers and footers.
- **Changes**: calls for what a spreadsheet program offers its users, from typing, filling, sorting and filtering to
  tables, pivot tables, charts (with the styles and color schemes of Excel's galleries, and shapes drawn in them), SmartArt
  diagrams, goal seek and scenarios, each step with undo and redo; workbooks several people changed are merged with their history.
- **Macros**: VBA runs in an interpreter of its own, with Excel's objects, events and dialogs, breakpoints and single
  steps. A macro reaches nothing outside the workbook that the program around it does not allow.
- **Queries and models**: Power Query's language M, connections and "Refresh All"; data models with measures in DAX,
  cube functions and pivot tables that ask them.

### PDF files

- **Reading**: pages as vector scenes, as self-contained HTML and as text with the place of every glyph, outlines,
  optional layers, form fields, metadata and the revisions saved in a file, by a parser and an interpreter of
  FreeSlate's own.
- **Changes**: pages inserted, deleted, moved, turned, cropped, joined and split; text and pictures on the page and what lies
  in front of what; layers; watermarks, headers, page and Bates numbers; comments of every kind with answers; links and bookmarks; form fields, new ones and their
  values; properties and attachments, each step with undo and redo.
- **Protection**: content blacked out so that nothing of it is left, hidden data found and removed, passwords, certificates and
  signatures.
- **Whole files**: made smaller, repaired, two versions compared, fields and comments made a part of the page. A file is written
  anew, or gets the changes as a new revision, which keeps every byte of it.
- **Scans**: their text is recognized on the computer itself, so that it can be searched and copied (languages with Latin letters;
  networks for others can be loaded), and pages that lie askew are turned straight.
- **Conversion**: Word documents with paragraphs, lists, tables, columns and footnotes, workbooks with numbers, formats and
  merged cells, and presentations with text boxes, tables and shapes that look like the pages.
- **Archives**: PDF/A-2 and PDF/A-3 files of any document, with a report of what had to be changed for it.
- **Not there yet**: text that flows from page to page.
- **More**: the guides to [editing](docs/pdf-editing.md), [conversion](docs/pdf-conversion.md) and [everything else](docs/pdf.md),
  and the [ISO 32000 coverage report](docs/pdf-conformance.md), which lists the implemented checks, the test evidence and the
  remaining gaps.

### OpenDocument files

- **Every kind**: texts and master documents, spreadsheets, presentations, drawings, charts, pictures, formulas and databases, as
  templates, as flat XML files, with a password or encrypted for the holders of OpenPGP keys.
- **Through the same engine**: a file is turned into the document of Office it means and drawn, changed and saved as one;
  effects, transitions, equations, pivot tables, form fields, tracked changes and scenes in space included.
- **Nothing gets lost on the way**: a file that is opened, changed and saved keeps what the engine has no words for, macros
  included, since only what changed is written; one nobody changed stays byte for byte as it was.
- **Databases** of LibreOffice Base open with their tables, queries, forms and reports, and answer questions in SQL.
- **Both ways**: any document can be saved in either format. The [guide](docs/opendocument.md) tells what each format has no
  words for, and what LibreOffice, Word, PowerPoint and Excel make of the files.

### Signatures

- **Files** of Word, Excel, PowerPoint and OpenDocument are signed with certificates, those of OpenDocument with OpenPGP keys
  too, with a comment, a role and a time stamp where wanted. Word, Excel and PowerPoint take the signatures as they take their own.
- **Checking** tells who signed, whether the program trusts the signer, and what was changed since. A file nobody changes keeps its
  signatures byte for byte.
- **Macros** are signed by themselves, **signature lines** are put into documents and sheets and show who signed them.
- **More**: the [guide to signatures](docs/signatures.md); PDF files have [their own](docs/pdf.md).

The feature catalogs ([PowerPoint](catalog/features/pptx.md), [Word](catalog/features/docx.md),
[Excel](catalog/features/xlsx.md), [OpenDocument](catalog/features/odf.md)) document every feature with the behavior that was
measured for it.

## Quick start

Requirements: the [.NET 10 SDK](https://dotnet.microsoft.com/download).

```sh
git clone https://github.com/hf75/FreeSlate.git
cd FreeSlate
dotnet build FreeSlate.slnx -c Release
```

There is no package yet; your program refers to a project here: to `FreeSlate.Skia` if it makes pictures and PDF files (the
engine comes along), else to `src/FreeSlate/FreeSlate.csproj`.

```sh
dotnet add reference ../FreeSlate/src/FreeSlate.Skia/FreeSlate.Skia.csproj
```

On Linux, Skia needs the system's `libfontconfig1`, which small container images lack.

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
XlsxConverter.ToFile("book.xlsx", "book.html", fonts: fonts);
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
// For archiving: PDF/A-2a (XMP metadata, an sRGB output intent, tags).
using (var pdf = File.Create("report-archive.pdf"))
    PdfExport.FromDocx("report.docx", pdf, archive: true);
// A slide or a page as a picture, here at twice its size.
File.WriteAllBytes("slide-1.png", SkiaScene.Png(PptxConverter.ToScenes("deck.pptx")[0], scale: 2));
```

`FreeSlate.Skia` draws what the converters lay out (`DocxConverter.ToScenes`, `PptxConverter.ToScenes`: one scene of
typed items per page or slide) on any Skia canvas (`SkiaScene.Draw`), as PNG (`SkiaScene.Png`) or as PDF
(`SkiaScene.Pdf`). The links of a document lead on in the PDF, and its headings, slides or sheets become bookmarks. The PDF
is tagged as Office tags its own: headings, paragraphs, lists, tables with their heads, notes, links, equations and pictures
with their descriptions, in reading order, for screen readers and for whatever takes texts out of PDF files. Where nothing
is missing (a title, the language, a description for every picture) it says that it conforms to PDF/UA-1.

### Changing and saving Word documents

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

### Changing and saving presentations

```csharp
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;

using var deck = PresentationDocument.New();            // or PresentationDocument.Open("deck.pptx")
deck.Placeholder(deck.Slides[0], PlaceholderKind.CenteredTitle)!.Text = "The year in numbers";

var slide = deck.AddSlide(1, "Title and Content");      // layouts by their names
var title = deck.Placeholder(slide, PlaceholderKind.Title)!;
var points = deck.Placeholder(slide, PlaceholderKind.Content)!;
title.Text = "What changed";
points.Text = "Two new ships\nA longer quay\nFewer delays";
deck.Format(points.Paragraphs[1], 2, 6, new TextFormatting { Bold = true, Color = "accent2" });   // "longer"

var box = deck.AddShape(slide, "roundRect", 620, 320, 220, 60, "See the chart");     // places in points
box.Look.Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromTheme(4, 0.4)), new GradientStop(1, StyleColor.FromTheme(4))] };
box.Link = SlideLink.Next;
points.AddEffectByParagraph(SlideEffectKind.Wipe);      // a click for each paragraph
deck.SetTransition(slide, new SlideTransition(SlideTransitionKind.Push, TransitionDirection.Up));

var numbers = deck.AddSlide(2, "Title Only");
deck.Placeholder(numbers, PlaceholderKind.Title)!.Text = "Passengers";
var chart = deck.AddChart(numbers, ChartKind.Column, new object?[,] { { null, "Ferries" }, { "2025", 61000 }, { "2026", 74000 } }, 60, 130, 600, 360);
chart.ChangeChart(c => c.Series[0].Labels = new DataLabels { Value = true });
deck.SetNotes(numbers, "Without the cruises.");

deck.Undo();                                            // and Redo
deck.Save("year.pptx");                                 // what was not changed stays as it was, byte for byte
```

What a call does to a presentation is what PowerPoint does for the same command, refusals included. The guide [Working with
presentations](docs/presentations.md) goes through what a program for slides needs, from text to animations, and tells what is
missing.

3D models (binary glTF 2.0 files) are added, turned and seen from elsewhere in all three kinds of documents; their frames
follow them as in Office, and the picture older programs show is drawn anew each time.

```csharp
var chair = File.ReadAllBytes("chair.glb");
var model = deck.AddModel(deck.Slides[0].Id, chair, x: 40, y: 120, width: 300);
var pose = deck.ModelOf(deck.Slides[0].Id, model)!;
deck.SetModel(deck.Slides[0].Id, model, pose with { RotationX = 20, RotationY = 35 });
using var report = WordDocument.Open("report.docx");
report.InsertModel(report.Beginning!.Value, 0, chair);                     // in the line, before its first character
File.WriteAllBytes("chair.png", ModelConverter.ToPng(chair, 800, 600));    // a model on its own
```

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

### OpenDocument files

```csharp
using FreeSlate;
using FreeSlate.Xlsx;

using (var letter = WordDocument.Open("letter.odt"))        // read and changed as a Word document
    letter.Save("letter.docx");
using (var deck = PresentationDocument.Open("deck.pptx"))
    deck.Save("deck.odp");                                  // the name says the format
using (var book = Workbook.Open("sales.ods"))
    book.Save("sales.xlsx");
PptxConverter.ToFile("deck.odp", "deck-odp.html");          // the converters and the PDF export take them, too
```

[OpenDocument files](docs/opendocument.md) goes through the kinds of files, passwords, signatures and databases, and tells what is
lost between the formats.

### Signing files

```csharp
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Opc;

using var certificate = X509CertificateLoader.LoadPkcs12FromFile("ann.pfx", "her password");
var signed = OfficeSignatures.Sign(File.ReadAllBytes("contract.docx"), new DocumentSigner(certificate) { Comment = "Approved" });
foreach (var signature in OfficeSignatures.Verify(signed))
    Console.WriteLine($"{signature.Signer}: {signature.State}");     // Ann Example: Untrusted, as long as nobody vouches for her
```

[Signatures](docs/signatures.md) tells of trust, time stamps, signature lines and signed macros.

### PDF files

```csharp
using FreeSlate;
using FreeSlate.Skia;

using var input = PdfDocument.Open("input.pdf");
Console.WriteLine($"{input.PageCount} pages, PDF {input.Version}");
var sheetOne = input.ReadPage(1);
Console.WriteLine(sheetOne.Text);
File.WriteAllBytes("first.png", SkiaScene.Png(sheetOne.Scene));
PdfConverter.ToFile("input.pdf", "input.html");                   // all pages in one self-contained HTML document
using (var converted = input.ToWord())                            // or ToWorkbook()
    converted.Save("input.docx");

using var edit = PdfEditSession.Open("input.pdf");
edit.RotatePages([1], 90);
edit.ReplaceText("2025", "2026");                                 // on all pages; the lines are broken anew
edit.MarkText("deadline");                                        // highlighted
edit.RedactText(PdfTextPatterns.EmailAddress);                    // taken out of the file, not only covered
edit.AddHeaderFooter(new() { FooterCenter = "{page} / {pages}" });
edit.Undo();
edit.Save("output.pdf");
```

[Editing PDF files](docs/pdf-editing.md) has all the calls, [From PDF to Word, Excel and PowerPoint](docs/pdf-conversion.md) tells what becomes
of a page, and [PDF in FreeSlate](docs/pdf.md) goes on to signatures, attachments, checks and static copies.

### Building a text editor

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

`EditSession` is the part of a text editor below its window, which your program supplies, over either kind of document
(`IEditableDocument`): the cursor and the selection as places in the text, typing, Backspace, Delete, Enter, line breaks and formats as a word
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

## Sample programs

Three small programs in the repository use the engine. They are there to try it out and to see how it is used; each covers
only a part of what the engine can do, and none of them shows workbooks.

| Program | What it does | Start |
|---|---|---|
| [Presenter](docs/samples.md#presenter) | shows a presentation and runs its slide show, in a web view | `dotnet run --project src/FreeSlate.Presenter -- deck.pptx` |
| [Viewer](docs/samples.md#viewer) | shows Word documents, presentations, OpenDocument and PDF files, on Windows beside Word's own pages, and lets their text be changed to try that out | `dotnet run --project src/FreeSlate.Viewer -- report.docx` |
| [Writing experiment](docs/samples.md#writing-experiment) | gives a sheet to write on without menus, to find out what an editor on this engine could look like; it opens no files | `dotnet run --project src/FreeSlate.Editor.Desktop` |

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
- **PDF files** go through a parser and an interpreter of their own into the same scenes. Changes are made to the objects of the
  file itself, so that text stays text.

Everything is implemented in this repository, from the decoders of Embedded OpenType, JPEG XR and TIFF to the EMF
player, the chart engine, the SmartArt layout engine and the glTF renderer. The engine uses
[HarfBuzzSharp](https://github.com/mono/SkiaSharp) for text shaping,
[Bouncy Castle](https://www.nuget.org/packages/BouncyCastle.Cryptography/2.7.0) for PDF signature algorithms and
[ZXing.Net](https://www.nuget.org/packages/ZXing.Net/0.16.11) for XFA barcode encoding.
Some barcode tables use data from [Zint](src/FreeSlate/Pdf/Zint-NOTICE.txt). The text in scans is recognized with two networks
of [PaddleOCR](src/FreeSlate.Ocr/Models/PaddleOCR-NOTICE.txt), which the engine computes itself.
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
| `FreeSlate.slnx` | the solution: the engine, the Skia backend and the sample programs |
| `src/FreeSlate/` | the engine: reads, lays out, calculates, draws, changes and saves files |
| `src/FreeSlate.Skia/` | the Skia backend: pages, slides and sheets drawn from their scenes, PNG and PDF |
| `src/FreeSlate.Ocr/` | recognizes the text in scanned PDF pages; a program needs it only for that |
| `src/FreeSlate.Presenter/` | sample: the presenter (Avalonia) |
| `src/FreeSlate.Viewer/` | sample: the viewer for Word documents, presentations, OpenDocument and PDF files (Avalonia) |
| `src/FreeSlate.Editor/` | sample: the writing experiment (Avalonia); in `Fonts/` the metric twins of Office's fonts, for any program |
| `src/FreeSlate.Editor.Desktop/`, `src/FreeSlate.Editor.Browser/` | its starts on the desktop and in the browser |
| `tools/Fidelity/` | builds the test decks through PowerPoint, renders references, measures fidelity |
| `tools/SpecTools/` | downloads the specifications, builds the format catalog, checks the feature catalog |
| `tools/XlsxCheck/` | asks Excel what it calculates, shows and does, and holds the engine against its answers |
| `tools/PdfCheck/`, `tools/PdfViewerCheck/` | checks of everything the engine does with PDF files, and of the viewer's PDF part |
| `tools/PdfScriptCheck/`, `tools/PdfScriptWorker/`, `src/FreeSlate.Pdf.Scripting/` | an optional, isolated [test host for scripts in PDF files](docs/pdf-script-adapter.md) |
| `tools/SmartArtForma/` | makes the engine's own SmartArt definitions: 159 layouts, 38 color schemes and 14 styles (Python) |
| `tools/SmartArtDecks/` | scripts that build SmartArt probe decks through PowerPoint |
| `catalog/format/` | format catalog: every element, attribute and type of PPTX, DOCX, XLSX and OpenDocument, linked to the specification |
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

- FreeSlate is a library: windows, menus and dialogs are up to the program built on it.
- Slides and pages look like Office's where the fonts they use are available: installed, embedded in the document,
  or in Office's cloud font cache. Elsewhere metric twins keep the lines and pages, in letters of slightly other shapes
  (see [Fonts](#fonts)); text in a font without a twin is set in a substitute with different metrics.
- Everything is measured on Windows and against Office for Windows (Microsoft 365); other versions differ in details.
- Word documents are laid out as pages, as Word prints them; FreeSlate does not reflow them to the window.
- A few rare cases still differ visibly, among them pies whose outside labels make PowerPoint shrink them, the axis
  intervals of some radar charts, text on circular WordArt paths, ActiveX controls, modern oblique 3D cameras with a
  rotation of their own, and some of the places where Word divides a word at a line's end. The feature catalogs list the
  known deviations per feature.
- Presentations: `.ppt` files of PowerPoint 97 to 2003 are not read, macros are kept, but not run
  ([what is missing](docs/presentations.md#what-is-missing)).
- In Word documents, what fields compute is not typed into; page numbers and references are worked out anew, but not which
  headings a table of contents lists. Charts and SmartArt are put in and taken out as a whole, and changes to the rows and
  columns of a table are not tracked.
- OpenDocument: macros are kept, but not run, and what only one of the two formats has words for gets lost between them
  ([what is lost](docs/opendocument.md#what-is-lost)).
- Workbooks: Python in Excel and functions that ask Microsoft's services keep their values unless the program around the
  engine answers them. The guides list what else is missing:
  [workbooks](docs/workbooks.md#what-is-missing),
  [macros, queries, data models](docs/macros-queries-models.md#what-is-missing).

## Contributing

Issues and pull requests are welcome. The guiding rule of the project: behavior is measured against PowerPoint, Word
and Excel, not guessed. A change that alters the rendering comes with the measurement behind it (a probe deck or document,
COM values or reference images) and keeps the fidelity of the test corpus (`Fidelity run generated`, `Fidelity run
docx/generated`) at least where it was; the measured behavior goes into the feature catalog
(`catalog/features/pptx.yaml`, `docx.yaml`, `xlsx.yaml` or `odf.yaml`, then `dotnet run --project tools/SpecTools -- features`).

## License

FreeSlate is released under the [MIT License](LICENSE).

The preset shape and text warp definitions in `src/FreeSlate/Resources/` are part of ECMA-376 (© Ecma International)
and included under Ecma's copyright policy; see [NOTICE](src/FreeSlate/Resources/NOTICE.md). The schemas in
`spec/ms-xsd/` are extracted from the Microsoft Open Specifications. PowerPoint, Word, Excel and Office are trademarks
of Microsoft; FreeSlate is not affiliated with Microsoft. The fonts in `src/FreeSlate.Editor/Fonts/` are under the SIL Open
Font License, each folder with its copy.
