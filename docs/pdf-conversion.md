# From PDF to Word, Excel and PowerPoint

`PdfDocument.ToWord` makes a Word document out of a PDF file, `PdfDocument.ToWorkbook` a workbook, and
`PdfDocument.ToPresentation` a presentation. The results are an ordinary `WordDocument`, `Workbook` and `PresentationDocument`:
they can be changed further, laid out, drawn, and saved in every format the engine writes, so also as `.odt`, `.ods` and `.odp`.

A PDF file holds letters, lines and pictures at places. It does not say what a paragraph, a table or a column is, unless it has
tags. The engine concludes that from where everything stands and takes the tags into account where there are some. That works
well for documents that were written with an Office program, and less well the more freely a page is designed. Compare
the result with the original where it matters.

- [To Word](#to-word)
- [To Excel](#to-excel)
- [To PowerPoint](#to-powerpoint)
- [For all of them](#for-all-of-them)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## To Word

```csharp
using FreeSlate;

using var pdf = PdfDocument.Open("report.pdf");
using (var document = pdf.ToWord())
    document.Save("report.docx");
using (var document = pdf.ToWord(new PdfWordOptions { Pages = [2, 3], Comments = false }))
    document.Save("two-pages.docx");
```

| On the pages | In the document |
|---|---|
| lines that belong together | paragraphs with their alignment, indents and distances; words divided at the ends of lines are whole again |
| the looks most of the text has | styles, headings among them |
| signs and numbers at the beginning of paragraphs | lists |
| grids of lines, colored cells, and rows of texts below each other | tables with merged cells, also over several pages, with rows repeated on each page |
| text in columns, pages of different sizes | sections |
| what stands at the edges of each page | headers and footers, with fields for the numbers of pages |
| notes at the foot of a page or at the end of the document | footnotes and endnotes |
| fields of a form | content controls, which can still be filled out |
| a list of headings with the numbers of their pages | a table of contents |
| pictures | pictures, with the text around them |
| lines and surfaces | shapes, or a vector picture where there are very many |
| boxes with lines from one to the other | one group of shapes, with the words in it |
| formulas with fractions, roots or sums | formulas, or drawings in the line with the formula as their description |

Text goes on from page to page, so that it can be edited, and breaks its lines and pages where the original did as far as
Word allows. Presentations are different: their pages keep everything at its place, in boxes. `PdfWordOptions.Layout`
chooses one or the other:

```csharp
using (var document = pdf.ToWord(new PdfWordOptions { Layout = PdfWordLayout.Fixed }))   // or Flowing
    document.Save("as-it-was.docx");
```

Good to know:

- Since Word 2013 justified lines take one more word if their spaces only have to become a little narrower for it. A document
  that never does so is written for the layout of Word 2010, so that its lines end where they did. Word then shows "Compatibility
  Mode" in the title of its window.
- Fields of a form stand in their line or cell as content controls with the name and the description of the field: texts, lists
  to choose from and boxes to tick. Word has no round ones of which only one can be chosen, so these become boxes with round
  signs. Passwords stay out, and scripts and the greatest length of a text are not taken over. With `Controls = false` the fields
  become text.
- Signs of fonts such as Wingdings need the same font on the computer on which the document is read.
- A formula that fits into a line stays text. Another one becomes a formula of Word if there is no doubt what each of its signs and
  lines means, and if Word can show it as large as it is: fractions and sums within a line of text get smaller there. Word sets
  formulas in a font of its own. All others are drawn, because a formula that was read wrongly would say something else. With
  `Equations = false` all of them are drawn and look as on the page.
- Letters along a curve, and what is drawn with a great many lines, stay drawings.

## To Excel

```csharp
using FreeSlate;

using var pdf = PdfDocument.Open("statement.pdf");
using (var book = pdf.ToWorkbook())
    book.Save("statement.xlsx");
using (var book = pdf.ToWorkbook(new PdfWorkbookOptions { Sheets = PdfWorkbookSheets.Tables }))
    book.Save("tables.xlsx");
```

`Sheets` says what gets a sheet of its own:

| Value | Sheets |
|---|---|
| `Pages` (the default) | one for each page. Pages that show parts of one printed sheet, and those over which a table goes on, share one |
| `Tables` | one for each table, also if it goes on over several pages. Everything else is left out |
| `Document` | a single one with all pages below each other |

**Cells.** Rows, columns and merged cells come from lines, colors and the places of the texts, and from the tags if there are
some. In what Excel has printed itself they are exact, because it cuts off each text at the edges of its cell. A text that was
cut off on paper is complete in its cell. Rows and columns that are repeated on each page are there once and are printed
as titles.

**Numbers.** A text becomes a number, a date, a time or an amount only if a number format shows exactly what the page shows.
The document itself tells how it writes them, or `PdfWorkbookOptions.Culture` does:

- 1.234,50 € becomes 1234.5 with the format of the page, (45) becomes -45 and 12 % becomes .12.
- Digits that are names stay text: those with leading zeros or more than 15 digits, phone numbers, versions, IP addresses.
- A date that could be read in two ways stays text if nothing else on the pages decides it.
- Units, fractions and the results of faulty formulas (#VALUE!) stay text. `Numbers = false` leaves everything as text.

**Looks.** Fonts, colors, patterns, gradients, lines, alignment, indents and turned text become those of the cells, and bars
behind numbers become data bars. Pictures keep their files and stand over the cells. Charts and drawings become vector
pictures, with their words as description.

**Paper.** The sheets print like the pages: with their paper, margins and scale, their page breaks, their headers and footers
with the numbers of the pages, and logos in them. If the document was not made by Excel, rows can need more room there, and the
print gets a little smaller to keep the pages.

**Names.** Sheets take their names from the bookmarks that lead to them, otherwise they are called like their pages.

## To PowerPoint

```csharp
using FreeSlate;

using var pdf = PdfDocument.Open("talk.pdf");
using (var deck = pdf.ToPresentation())
    deck.Save("talk.pptx");
using (var deck = pdf.ToPresentation(new PdfPresentationOptions { Pages = [1, 4], Comments = false }))
    deck.Save("two-slides.pptx");
```

Each page becomes a slide on which everything stands where it stood, and everything can be edited:

| On the pages | On the slides |
|---|---|
| paragraphs and lists below each other | one text box with the paragraphs, their bullets and numbers, distances and alignment |
| the heading of a page | the title of the slide, so that it is named in the outline and in the list of slides |
| tables | tables with merged cells, colors, lines and margins |
| pictures | pictures with their files as they were |
| lines and surfaces | shapes, groups of them, or a vector picture where there are very many |
| a color or picture over the whole page | the background of the slide |
| the numbers of the pages | fields that count the slides |

Good to know:

- The slides have the size that most of the pages have. Pages of another size stand in the middle, and larger ones are made
  smaller.
- A text box is a little wider than its text, and a line that ends before its box does ends with a line break. Therefore the lines
  end where they did, also if the letters of another font are not exactly as wide.
- PowerPoint always underlines links, has no dots in front of a tab stop, and cannot make letters narrower. The dots are written
  as text, and narrower letters stand closer together.
- A formula with fractions or roots is a drawing in its text. Charts and diagrams are shapes with texts.
- What a page shows only after a click or while it changes is not in a PDF file: there are no animations and transitions.

## For all of them

- **Comments** come along with their answers: a note as a comment of the nearest word or cell, marked text as a comment of
  that text, and on slides at their places. Text boxes, stamps and strokes are drawn. `Comments = false` leaves them out.
- **Links** lead to the web, to files, and to the same places or slides of the new document. Scripts are left out.
- **Form fields** become their values, as they are at the moment, also if nobody has saved them yet. In Word they can still
  be filled out.
- **Scanned pages** give the text that has been [recognized](pdf-editing.md#text-in-scans) on them. Without that they stay
  pictures.
- **Layers** are taken as they are switched. What nobody can see on the page, such as white text on white paper, is left out.
- **Hebrew and Arabic** are turned into the order in which they are read. A sheet that is filled from the right gets its
  first column at the right.
- **Properties**: title, author, subject, keywords and the date come along.
- A file has to allow copying its content, otherwise an `UnauthorizedAccessException` is thrown.
- Pages can be chosen and are taken in the order in which they are named. A `CancellationToken` stops each of the calls.

## How it is checked

- **Word**: 114 documents of other projects were printed by Word, converted back and laid out by the engine once more. 99.4 % of
  their 409,553 words are there again, and 88 % stand on the page they stood on. Word itself opened and printed every result.
- **Excel**: 111 workbooks of other projects were printed by Excel and converted back. 98.9 % of their 18,952 texts and numbers
  are in a cell of their own again, and 98.4 % of the neighbors are neighbors again. Without the tags that Excel gives its PDF
  files it is 98.0 % and 94.6 %. Excel itself opened and printed every result: on four of five pages nine of ten words stand
  within 1.5 points of their old place.
- **PowerPoint**: 115 presentations were exported to PDF by the engine, converted back and printed by PowerPoint itself, which
  opened every one of them. 93 % of their 13,270 words stand within 4 points of their old place, and 87 % within 1.2 points.
  Most of the others belong to formulas and turned labels, which PowerPoint does not print as words. It also opened and printed
  all of 152 other files, among them standards, reports and printed workbooks.
- Some 750 other files, among them standards, books, forms, slides and scans, become Word documents without an error.
- `tools/PdfCheck` has the checks `test_word_conversion.py`, `test_workbook_conversion.py` and `test_slide_conversion.py`, and the
  commands `word input.pdf output.docx`, `workbook input.pdf output.xlsx` and `slides input.pdf output.pptx`.

## What is missing

- **Word**: matrices, cases and letters with a line or an arrow above them do not become formulas of Word. Lines of Chinese and
  Japanese text without punctuation at their ends are not always joined to a paragraph.
- **Excel**: formulas behind the numbers are not in a PDF file and cannot be found again. Charts are pictures, and
  small boxes to tick are drawings. The numbers of rows and letters of columns, if they were printed, are cells like others.
- **PowerPoint**: each slide is complete in itself. What repeats on all of them is not taken out into a master, and charts do not
  become charts again.
