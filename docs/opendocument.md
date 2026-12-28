# OpenDocument files

OpenDocument (ISO/IEC 26300) is the format of LibreOffice, Apache OpenOffice and other programs. FreeSlate reads and writes
its files: texts, spreadsheets, presentations, drawings, databases, and charts, pictures and formulas that are files by
themselves, with their templates and their flat XML files.

There are no calls of their own for them. A text opens as a `WordDocument`, a presentation as a `PresentationDocument`, a
spreadsheet as a `Workbook`, and from there on they are laid out, drawn, searched, changed and saved as Office's files are.
Any document is saved in either format, so opening and saving also converts between the two.

- [Kinds of files](#kinds-of-files)
- [Opening and saving](#opening-and-saving)
- [Objects that are files by themselves](#objects-that-are-files-by-themselves)
- [Databases](#databases)
- [Whose reading counts](#whose-reading-counts)
- [What is lost](#what-is-lost)
- [What Office makes of these files](#what-office-makes-of-these-files)
- [How it is checked](#how-it-is-checked)

## Kinds of files

| Files | What they hold | Opened with | Written by |
|---|---|---|---|
| `.odt`, `.ott`, `.fodt` | a text, a template, a text as one XML file | `WordDocument`, `DocxConverter` | `WordDocument.Save` |
| `.odm` | a master document: chapters that are files of their own, shown as the file holds them | the same | the same, as one text |
| `.oth` | a template for web pages | the same | |
| `.odp`, `.otp`, `.fodp` | a presentation | `PresentationDocument`, `PptxConverter` | `PresentationDocument.Save` |
| `.odg`, `.otg`, `.fodg` | a drawing; its pages are slides | the same | the same |
| `.ods`, `.ots`, `.fods` | a spreadsheet | `Workbook`, `XlsxConverter` | `Workbook.Save` |
| `.odb` | a database; its tables are sheets | the same | the same |
| `.odc`, `.odi` | one chart, one picture; a slide of its size | `PresentationDocument`, `PptxConverter` | a presentation or a text that shows nothing else |
| `.odf` | one formula; a text that holds it | `WordDocument`, `DocxConverter` | the same |

What a file is, its content says, not its name. The name matters for saving.

## Opening and saving

```csharp
using FreeSlate;
using FreeSlate.Docx;
using FreeSlate.Skia;
using FreeSlate.Xlsx;

using (var letter = WordDocument.New("Liberation Sans", size: 11))
{
    letter.Insert(letter.Blocks.OfType<ParagraphBlock>().First().Id, 0, "Dear Ms Miller,");
    letter.Save("letter.odt");                              // the name says the kind of file
    letter.Save("letter.fodt");                             // the same text as one XML file
    letter.Save("secret.odt", "open sesame");               // encrypted
}
using (var letter = WordDocument.Open("secret.odt", "open sesame"))
{
    Console.WriteLine(letter.Text(letter.Beginning!.Value));   // Dear Ms Miller,
    letter.Save("letter.docx");                             // for Word
    var bytes = letter.ToArray(WordFormat.OpenDocument);    // or the bytes of a file
}
```

Presentations and spreadsheets do the same, and the converters and the PDF export take the files as they take Office's:

```csharp
using (var deck = PresentationDocument.Open("deck.pptx"))
{
    deck.Save("deck.odp");
    deck.Save("deck.odg");                                  // a drawing with a page for each slide
}
PptxConverter.ToFile("deck.odp", "deck.html");              // with its slide show
DocxConverter.ToFile("letter.odt", "letter.html");
using (var pdf = File.Create("letter.pdf"))
    PdfExport.FromDocx("letter.odt", pdf);

using (var book = Workbook.Create("Stock"))
{
    book.Sheets[0].PasteText("A1", "Item\tCount\nInk\t3\nPens\t40");
    book.Sheets[0].Enter("B4", "=SUM(B2:B3)");
    book.Sheets[0].AddChart(ChartKind.Column, "A1:B3", "D1");
    book.Recalculate();
    book.Save("stock.ods");
}
using (var book = Workbook.Open("stock.ods"))
    Console.WriteLine($"{book.Format}: {book.Sheets[0].Formula("B4")} is {book.Sheets[0].Text("B4")}");   // OpenDocument: =SUM(B2:B3) is 43
```

A missing or wrong password throws `FreeSlate.Opc.PasswordException`. All ways OpenDocument files are encrypted with a
password are read; files are written with AES-256 and a key derived by PBKDF2, which older programs read too. Files encrypted
for the holders of OpenPGP keys are not opened. Flat files and databases have no password.

Unlike Office's files, an OpenDocument file is written anew as a whole when it is saved: what the engine does not know falls
away. [What is lost](#what-is-lost) names it.

## Objects that are files by themselves

A chart (`.odc`), a picture (`.odi`) or a formula (`.odf`) opens as a document that shows it and nothing else, and such a
document is saved as one:

```csharp
using (var note = WordDocument.New("Liberation Serif"))
{
    var line = note.Blocks.OfType<ParagraphBlock>().First().Id;
    note.InsertMarkup(line, 0, "<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>");
    note.Save("fraction.odf");
}
DocxConverter.ToFile("fraction.odf", "fraction.html");
```

A document that holds more than the one object throws a `NotSupportedException` that says so. Objects within texts, sheets and
slides need no care: charts and formulas are read and drawn by the engine, embedded texts and spreadsheets stay files that can
be opened, and all of them are written as documents within the document, as LibreOffice does it.

## Databases

A database file (`.odb`) of LibreOffice Base holds its data itself, in one of two ways: as files of HSQLDB 1.8 or as a backup of
Firebird. Both are read. Every table becomes a sheet with a table on it, its columns typed, and the database's queries become
queries of the workbook, which work their SQL out on these tables. A workbook is saved as a database with a table for each
table and each sheet with values.

```csharp
using (var stock = Workbook.Open("stock.ods"))
    stock.Save("stock.odb");
using (var stock = Workbook.Open("stock.odb"))
    Console.WriteLine($"{stock.Format}: {stock.Sheets[0].Tables.Single().Name}");   // Database: Stock
```

Forms and reports are not shown, pictures and other bytes in tables stay out, and a file that only names a database elsewhere,
on a server or in other files, is refused.

## Whose reading counts

The standard leaves much open, and programs differ in what they make of a file. The engine reads a file as its author sees it:

- A file means what the standard says, and where the standard says nothing, what LibreOffice does with it. It writes most of
  these files.
- Files Word, PowerPoint and Excel wrote are read the way these programs read them.
- Word and PowerPoint served as the comparison for texts and presentations where they show what the author saw. Where they do
  not, they are not followed: PowerPoint glues the bullets of LibreOffice's lists to their text and drops the indents, Word
  puts an empty paragraph behind every footnote of its own `.odt` files.
- Spreadsheets are read as Excel reads them, cell by cell, and beyond that with what Excel passes over: controls, sparklines,
  the captions and filters of pivot tables.

Written files follow the standard as well, with LibreOffice's additions for what it has no words for (blurred shadows, glow, soft
edges, gradients of many colors, sparklines). Texts say the settings LibreOffice gives documents that come from Word, so that
it lays them out Word's way. Where neither has words, as for the name of a preset shape, the file carries a hint in a namespace
of its own, which other programs pass over and the engine finds again.

## What is lost

Reading passes over macros, signatures, RDF statements and image maps. Fields the engine has no counterpart for show the text the
file holds for them, and links to other files show what the file holds of those.

Writing keeps what the format has words for. It has none, or the engine does not use them, for:

- **All documents:** macros, digital signatures, custom XML parts; lines of several strokes and lines or letters in a gradient's
  colors, which get one line and one color; inner and skewed shadows and reflections.
- **Texts:** picture borders of pages, the vertical alignment of a page's text, gradients and pictures behind pages (their main
  color stays), bar tabs, cell spacing; what a format was before a tracked change, tracked changes of tables; sources of
  citations; formulas in fields, whose last result stays.
- **Presentations:** Office's newer transitions, effects of parts of a chart or a diagram, which become effects of the whole,
  sections, shapes in space in all their materials; 3D models are written as their pictures.
- **Spreadsheets:** queries, data models, slicers and timelines; pivot tables with calculated fields or records from outside the
  workbook, whose cells stay, and of others the filters by value other than the first or last few; the formulas of `LAMBDA`
  functions and data tables, whose values stay; charts of Office 2016 (waterfall, treemap and others), which become pictures;
  the history of a shared workbook. A sheet protected with a password is refused, as Excel refuses it.
- **Databases:** everything but the values of tables, their types and the queries.

The [feature catalog](../catalog/features/odf.md) goes through the format element by element, with what is done of it, in part or
not at all.

## What Office makes of these files

Whoever gives an OpenDocument file to a user of Office should know what will be seen of it. All of this was observed with files
the engine wrote, and most of it with Office's own as well:

- **Word** opens the texts. It takes no tracked changes and hardly any form fields out of an `.odt` file, and writes none itself.
- **PowerPoint** opens the presentations. It gives up a slide's animations at the first effect it does not know, shows every
  formula at 18 points, and shows no glow, no soft edges, no warped text and no text in columns.
- **Excel** opens `.ods` and `.ots` files, but none with a password, and shows a `.fods` file as a list of its XML. It passes over
  controls, sparklines and tracked changes. Preset shapes become free forms that look the same. Pivot tables work, except that
  those whose source is a whole table cannot be refreshed; Excel's own `.ods` files have the same fault.

## How it is checked

- About 3,200 texts, presentations, drawings and objects and about 1,100 spreadsheets of LibreOffice, Apache Tika, pandoc, the
  ODF Toolkit and others are read. What Word, PowerPoint and Excel make of them was held against it, and the thumbnails and
  replacement pictures LibreOffice stores in its files.
- The documents, presentations and workbooks of the engine's own [test corpus](fidelity.md) and those of other projects are
  written, read again and drawn: the pages before and after are compared as pictures and word by word.
- Word, PowerPoint and Excel open the files written from the corpus, and Word shows 20 of its 29 texts more like the original than
  its own `.odt` files.
- Written files are held against the schema of OpenDocument 1.3.
- `XlsxCheck small odf` runs the steps for passwords, flat files, transitions, formulas, databases and damaged files;
  `odfsheets` and `odfpivots` those for spreadsheets.

LibreOffice itself has not opened any of the files yet: it is not installed where the engine is measured. Reports of what it
shows differently are welcome.
