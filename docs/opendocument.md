# OpenDocument files

OpenDocument (ISO/IEC 26300) is the format of LibreOffice, Apache OpenOffice and other programs. FreeSlate reads and writes
its files: texts, spreadsheets, presentations, drawings, databases, and charts, pictures and formulas that are files by
themselves, with their templates and their flat XML files.

There are few calls of their own for them. A text opens as a `WordDocument`, a presentation as a `PresentationDocument`, a
spreadsheet as a `Workbook`, and from there on they are laid out, drawn, searched, changed and saved as Office's files are.
Any document is saved in either format, so opening and saving also converts between the two.

- [Kinds of files](#kinds-of-files)
- [Opening and saving](#opening-and-saving)
- [What stays when a file is saved](#what-stays-when-a-file-is-saved)
- [Passwords, keys and signatures](#passwords-keys-and-signatures)
- [Objects that are files by themselves](#objects-that-are-files-by-themselves)
- [Form fields](#form-fields)
- [Databases](#databases)
- [Whose reading counts](#whose-reading-counts)
- [What is lost](#what-is-lost)
- [What other programs make of these files](#what-other-programs-make-of-these-files)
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
using FreeSlate.Opc;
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

A missing or wrong password throws `FreeSlate.Opc.PasswordException`.

## What stays when a file is saved

A file of OpenDocument that was opened is not written anew when it is saved. The engine changes the original in place, and only
where the document changed. What it has no words for stays as it was: macros, RDF statements, the settings of the program that
wrote the file, styles nobody uses. A document nobody changed is saved byte for byte as it was opened.

This goes for a file that keeps its kind: an `.odt` saved as `.odt`, as `.ott` or as `.fodt`. What comes from a file of Office or
goes to another kind is written anew, and so is, seldom, an opened file with a change that cannot be carried out in it: of 20,087
changed versions of some 2,700 texts these were 31. What that costs is told under [What is lost](#what-is-lost).

## Passwords, keys and signatures

All ways files of OpenDocument are encrypted with a password are read, and files encrypted for the holders of OpenPGP keys are
opened with such a key. Files are written with AES-256, and a key derived from the password by PBKDF2, which older programs read
too, or encrypted for the holders of keys. Flat files and databases have no password.

`IsSigned` and `VerifySignatures` tell of a file's signatures as they do for Office's: of the whole document or of its macros
alone, made with a certificate (X.509, XAdES) or with an OpenPGP key. `Save` and `ToArray` take an `OpenDocumentSecurity` with the
password or the keys of those who may read the file, and with those who sign it:

```csharp
using (var letter = WordDocument.Open("letter.odt"))
{
    letter.Save("signed.odt", new OpenDocumentSecurity { Signers = [new DocumentSigner(certificate) { Comment = "Approved" }] });
    letter.Save("for-ann.odt", new OpenDocumentSecurity { Recipients = [OpenPgpKey.Open("ann.asc")] });
}
using (var letter = WordDocument.OpenWithKey("for-ann.odt", OpenPgpKey.Open("ann-secret.asc", "her passphrase")))
    Console.WriteLine(letter.Text(letter.Beginning!.Value));   // Dear Ms Miller,
using (var letter = WordDocument.Open("signed.odt"))
{
    var trust = new SignatureTrust { Roots = [new SignerCertificate(certificate.RawData)] };
    foreach (var signature in letter.VerifySignatures(trust))
        Console.WriteLine($"{signature.Scope}: {signature.Signer}, {signature.State}, {signature.Comment}");   // Document: Ben Example, Valid, Approved
}
```

A signed file that is saved unchanged keeps its signatures. One that was changed loses that of the document; that of its macros
stays, since these are not changed. Whom to trust the host says: the engine asks neither a service nor the stores of the machine.
Word, Excel and PowerPoint files are signed in the same way: see [Signatures](signatures.md).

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

## Form fields

The form fields of texts, slides and sheets are drawn as LibreOffice draws them, with what they hold now: texts, numbers, dates,
times, amounts of money, check boxes, radio buttons, lists, buttons, frames, bars, pictures, and the tables of a form that shows a
database. Fields of an XForm show what its data say at the place they are bound to, worked out where the model says how, and lists
take their entries from there. Data that lie in other files are not fetched, and nothing is sent.

Words that replace those of a field are its value from then on, if they look the way the field shows its value ("04.05.2023" in
one for dates). Else the field is a plain shape in the saved file. On sheets the fields are the controls of a workbook
(`Worksheet.Controls`) that work: with linked cells, entries, limits and states.

## Databases

A database of LibreOffice Base (`.odb`) opens as a workbook: each of its tables and views is a sheet, with the widths, the formats,
the order and the filter it has there. The engine reads and writes the two databases such files hold, HSQLDB 1.8 and Firebird 3,
by itself. A file that only names a database elsewhere, on a server or in another file, shows what LibreOffice keeps beside it;
nothing is fetched. A workbook saved as `.odb` becomes a database with a table for each of its tables.

What a sheet has no room for is in `Workbook.Database`: types, keys, relations, defaults and descriptions of the tables, the
queries, the forms and the reports.

```csharp
using (var shop = Workbook.Open("shop.odb"))
{
    var data = shop.Database!;

    // A report as the text it prints, a form with its second record.
    using (var report = data.Reports.Single(r => r.Name == "Sales by region").OpenText())
        report.Save("by region.odt");
    using (var form = data.Forms[0].OpenText(record: 1))
        form.Save("second sale.docx");

    // Questions in SQL are worked out on the rows as the sheets have them.
    data.Tables[0].Sheet!["D2"] = 99.5;
    data.SetQuery("Regions", "SELECT \"Region\", SUM(\"Amount\") AS \"Sum\" FROM \"Sales\" GROUP BY \"Region\"");
    foreach (var row in data.Read("Regions").Rows)
        Console.WriteLine($"{row[0]}: {row[1]}");

    // The changed row and the new query go into the file; all the rest stays as it was.
    shop.Save("shop2.odb");
}
```

- **Queries** may ask whatever the database itself would answer to a `SELECT`, with joins, groups, unions and inner queries, and
  get the same answer. `Read` takes the name of a table or a query, or a question itself; a query's parameters stand in
  `Parameters`.
- **Reports** become the text or the spreadsheet that LibreOffice's report builder would print, with groups, functions, formulas,
  conditional looks, pictures and charts. Two things are done otherwise: a head repeated on a new page tells of the group on that
  page, and a function of a group within that group's own section goes by its value.
- **Forms** become the text or the sheet they are drawn on, their fields and tables filled with a record, forms within forms too.
- **Saving** writes only what was changed: rows, columns, tables, queries, looks. A table that got another name is followed in
  relations, queries, views, forms and reports; a column is not. What the database would refuse (a row without a key, two with the
  same, one that names a row there is not) ends in an `InvalidOperationException` that names table, column and value.
- Tables of a second schema stay in the file, but are not shown, and a database that has a password cannot be written. Forms and
  reports can be opened, not made or changed.

## Whose reading counts

The standard leaves much open, and programs differ in what they make of a file. The engine reads a file as its author sees it:

- A file means what the standard says, and where the standard says nothing, what LibreOffice does with it. It writes most of
  these files.
- Files Word, PowerPoint and Excel wrote are read the way these programs read them.
- Word and PowerPoint served as the comparison for texts and presentations where they show what the author saw. Where they do
  not, they are not followed: PowerPoint glues the bullets of LibreOffice's lists to their text and drops the indents, Word
  puts an empty paragraph behind every footnote of its own `.odt` files.
- What the cells of a spreadsheet hold is read as Excel reads it, and beyond that with what Excel passes over: controls,
  sparklines, scenarios, the captions and filters of pivot tables, the history of changes.
- On paper a spreadsheet of another program than Excel looks as LibreOffice prints it: how large everything is, which sheets,
  cells and pages print, numbers in narrow columns, dates that go by the reader's language, turned text, border lines, objects,
  and in charts how axes are divided and what becomes of names that do not fit. On the screen its rows are as high as in Excel.
- In a text of another program than Word, what the standard leaves open goes as in LibreOffice: where lines and pages end, how
  far lines stand apart, which of two lines shows where cells meet, which line closes a table at the edge of a page, the room
  between Asian and other letters, what spaces at the end of a line show, how far shadows reach. Rows of an exact height cut what
  does not fit. What a file says is not to be printed is left off the pages.
- Some of it goes by the program and version that wrote the file, as in LibreOffice: the sides "start" and "end", angles without a
  unit, colors nobody named, whether the words of a shape break at its sides.
- On the slides of another program than PowerPoint the lines are as high and the letters as wide as LibreOffice makes them, words
  begin behind the label of their list as there, and a text that shrinks to its shape does so in LibreOffice's steps: it gets the
  same size there and here.
- The values of a spreadsheet stand as the file has them until something changes or a calculation is asked for, as in Excel;
  LibreOffice works out every formula when it opens a file. If all formulas of a file say 0, nobody ever worked them out: then
  the engine does it on opening.
- Excel takes the two values of bubble charts in the other order than the standard and LibreOffice, and draws nets the other way
  round. The engine does so for the files Excel wrote alone.

Written files follow the standard as well, with LibreOffice's additions for what it has no words for (blurred shadows, glow, soft
edges, gradients of many colors, sparklines, labels and curves of charts). Texts say the settings LibreOffice gives documents that
come from Word, so that it lays them out Word's way. Where neither has words, as for the name of a preset shape, the file carries a
hint in a namespace of its own, which other programs pass over and the engine finds again.

Some things are not done as in LibreOffice. In a spreadsheet, words are hyphenated neither in cells nor in the names of axes, and a
second axis no series of a chart goes by is not shown. In a text, tracked changes stand as if they were accepted, where LibreOffice
prints them marked, and the notes of a section that gathers its own stand at the foot of the page or at the end of the text.

## What is lost

A file that is changed in place loses nothing (see [above](#what-stays-when-a-file-is-saved)). One that is written anew has only
what the engine reads and the format has words for. These have none, or the engine does not use them:

- **All documents:** macros, custom XML parts; lines of several strokes and lines or letters in a gradient's colors, which get one
  line and one color; inner and skewed shadows and reflections.
- **Texts:** picture borders of pages, the vertical alignment of a page's text, gradients and pictures behind pages and paragraphs
  (their main color stays), bar tabs, cell spacing; what a format was before a tracked change, tracked changes of tables; links to running
  programs (DDE), whose last text stays: virus scanners take Word's fields for them for an attack.
- **Presentations:** Office's newer transitions, effects of parts of a chart or a diagram, which become effects of the whole,
  sections, shapes in space in all their materials; 3D models are written as their pictures.
- **Spreadsheets:** queries, data models, slicers and timelines; pivot tables with calculated fields or records from outside the
  workbook, whose cells stay, and of others the filters by value other than the first or last few; the formulas of `LAMBDA`
  functions and data tables, whose values stay; charts of Office 2016 (waterfall, treemap and others), which become pictures;
  filters by color; printing in black and white or as a draft. A sheet whose password is known only by the hash Excel stores since
  2013, and a protected history of changes, cannot be written: saving throws an `InvalidOperationException` that says so. Taking
  the protection away, or protecting the sheet anew, helps.
- **Databases:** nothing in a file that was opened as a database. A workbook of another kind, saved as one, keeps its tables with
  their values and types and its queries; one that was opened as a database and is saved as a workbook, the same.

The [feature catalog](../catalog/features/odf.md) goes through the format element by element, with what is done of it, in part or
not at all.

## What other programs make of these files

Whoever hands on a file of OpenDocument should know what will be seen of it. All of this was observed with files the engine wrote,
and most of it with the programs' own as well:

- **LibreOffice** opens all of them. Of the words of 721 Word and PowerPoint files of other projects, 76 % stand within two points
  of their place in the original when it prints the engine's `.odt` or `.odp` of them, and 65 % when it opens the original itself;
  the places are those the engine gives the words in the original. It shows these things in its own way:
  - A text in a turned shape stands level where it holds a table, a picture or a field, and lists in turned shapes lose their signs.
    Stacked letters become vertical text, and vertical text whose columns run from left to right stands level.
  - Where a text is too long for a shape that does not grow, it begins at the top, and only lines that fit wholly are seen.
  - Links in comments on slides are blank.
  - Charts have no pies among other kinds and no surfaces, stack only the kind of their first series, and know no logarithms but to
    the base of 10 and no units but powers of a thousand.
  - All formulas are worked out anew on opening. Functions it does not know, such as `GROUPBY`, `PIVOTBY`, `TRIMRANGE`, `REGEXTEST`
    and those for cubes, then show an error in place of the value the file holds.
  - Drawings and form fields that begin in hidden rows or columns are hidden with them.
  - Of links to other workbooks it finds the values the file keeps only where the link is a whole address. Where a workbook with
    such links is not saved by its path, set `Workbook.FileName` to the path it will have.
- **Word** opens the texts. It takes no tracked changes and hardly any form fields out of an `.odt` file, and writes none itself.
- **PowerPoint** opens the presentations. It gives up a slide's animations at the first effect it does not know, shows every
  formula at 18 points, and shows no glow, no soft edges, no warped text and no text in columns.
- **Excel** opens `.ods` and `.ots` files, and shows a `.fods` file as a list of its XML. It opens none with a password, and that
  goes for the password of a single sheet or of the workbook's structure too, whoever wrote the file: where Excel is to read it, take
  the password away first; a protection without one stays. It passes over controls, sparklines, scenarios, arrows and tracked
  changes. Of notes it reads the place, the size and the text, not the colors, and lists of entries that hold commas it takes
  apart. An Excel in another language than English shows the middle part of headers and footers as part of the left one, out of its
  own files too. A link in a cell whose text has several looks or lines is lost there, the text stays. Filters by patterns ("begins with",
  "contains") work there and in LibreOffice. Preset shapes become free forms that look the same. Pivot tables work, except that those
  whose source is a whole table cannot be refreshed; Excel's own `.ods` files have the same fault. In charts it
  exchanges the axes of bubbles, draws nets the other way round, calls series with a typed name "Series1", shows no mean values and
  no forecasts of trend lines, and makes a plain pie of one with a second plot.

The other way round, Office opens what the engine saves of files of OpenDocument as its own kinds: Word all 2,713 texts, PowerPoint
all 481 presentations and drawings, Excel all 1,335 workbooks of the test files. Some things give way for that. A connector whose way
PowerPoint has no kind of is a plain line, a page wider or higher than 56 inches is shown at 56, no more than 4,091 styles go into a
text (the ones in use do), and what Excel takes in no workbook is put right, as told in the
[guide to workbooks](workbooks.md#other-formats).

## How it is checked

- About 3,200 texts, presentations, drawings and objects and about 1,350 spreadsheets of LibreOffice, Apache Tika, pandoc, the
  ODF Toolkit and others are read, drawn and compared word by word with what LibreOffice 26.8 prints. Of the words of the 1,984
  texts, presentations and drawings that print with the same fonts in both, 89 % stand within two points of their place there; 1,481
  of these files are alike in every word, and 3,016 of 3,047 have as many pages. Of the words of 1,262 spreadsheets it is 94 %, and
  1,249 have as many pages.
- The documents, presentations and workbooks of the engine's own [test corpus](fidelity.md) and those of other projects are
  written, read again and drawn: the pages before and after are compared as pictures and word by word. LibreOffice, Word,
  PowerPoint and Excel open what was written, and what LibreOffice prints of it is compared with Office's print of the original.
  After writing and reading again 99.6 % of the words of 514 Word documents and 98 % of those of 140 presentations stand where they
  stood, and 490 and 122 of these files are the same in every word. Of 2,370 workbooks 2,331 were written and read back, 1,776 of
  them with no difference in anything that is compared: values, formulas, looks, rules, names, sizes and objects.
- Files are opened, changed at a random place, saved and read again: everything but the change has to be as before. Of 20,087
  changed versions of texts 31 had to be written anew, all others were changed in place; of 42,453 of spreadsheets 112 had a
  difference in another place than the change.
- Written files are held against the schema of OpenDocument 1.3. What departs from it does so on purpose: LibreOffice's additions,
  words of Office's own files for text on its side, and the engine's own hints.
- `XlsxCheck small` runs the steps, by the names `odf`, `odftexts`, `odfshapes`, `odfplaces`, `odfcontrols`, `odfpictures`,
  `odfcharts`, `odfcarried`, `odfwritten`, `odfpages`, `odfpaint`, `odfsheets`, `odfpivots`, `odftools`, `odfhistory`,
  `odfdatabases`, `odfsignatures` and `odfoffice`. `odfplaces` and `odfpages` compare the places of single words and lines with
  those LibreOffice gave them, `odfpaint` the colors; `sheetpaint` and `officepaint` do so with Excel and PowerPoint.

The engine draws with the fonts it finds or ships. Where a file names one that is missing, LibreOffice may take another one, and
lines break elsewhere.
