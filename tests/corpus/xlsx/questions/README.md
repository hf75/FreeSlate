# Questions to Excel

Each `.txt` file here fills the cells of a new workbook and asks for the results of formulas. Excel answers them once
(`XlsxCheck oracle <file or folder>`, needs Excel on Windows) and its answers are kept next to the file as `.json`, one
line per question. `XlsxCheck functions` then holds the engine against the answers, without Excel.

Formulas are written as files write them: English function names, a comma between arguments, a point in numbers.
The answers come from a German Excel: texts it makes of numbers and dates (`TEXT`, `&`, `FIXED`) are German, and the
engine is checked with the same language.

```
# a comment
sheet Data                       the lines after it work on the sheet "Data" (made when first named; "Sheet1" before any)
A1 = 5                           a number
A2 = "text"                      a text (a JSON string: \" and \\ inside)
A3 = TRUE                        a logical value
A4 = #N/A                        an error value
A5 = =SUM(A1:A2)                 a formula as today's Excel takes it (a result of several values spills)
A6 = legacy =A1:A2*2             a formula as older files hold it (implicit intersection)
A7:A8 = array =A1:A2*2           an array formula entered for a range
B1:C2 = [[1,2],[3,"x"]]          a block of constants from its first cell on, row by row; null leaves a cell empty,
                                 a text that reads as an error value ("#N/A") is one
B1 format 0.00                   a number format, in English notation
name Total = =Data!$A$1:$A$2     a defined name of the workbook; "name Data!Local = …" for a name of a sheet
table Sales = A10:C13            a table over the range, its first row the headers; "; noheader" after the range makes a
                                 table of a range without headers, which moves down for the row Excel puts above it
hide 3:5                         rows of the sheet hidden by hand (not by a filter); "hide 4" for one row, "hide C:D"
                                 for columns
B3:E8 datatable A1,B1            a data table over the range (what-if analysis), its row input cell and column input
                                 cell; ",B1" or "A1," for one of them (the first row and column hold values and formulas)
iterate 100 0.001                iterative calculation on, with the most iterations and the smallest change; "iterate
                                 off" turns it off. Excel calculates after every cell it is given, every question and
                                 every question emptied, and for a sheet added and named; the replay does as often
lotus on                         the sheet's formulas calculated by the rules of Lotus 1-2-3; "lotus off" as Excel's
                                 own again
compatibility 1                  the workbook calculated by the older of Excel's compatibility versions, as every
                                 workbook without that setting is; new ones, such as those of the questions, have 2
calculation each                 the engine calculates what changed after every line, as Excel does on its own, and not
                                 everything once when it is asked: formulas that lead back to themselves notice it
calculation manual               Excel calculates a formula as it is entered and nothing else

? =SUM(A1:A3)                    a question: the formula at a free cell of the current sheet
?legacy =A1:A3*2                 the same as a formula of older files
?@D2 =A1:A3                      a question at a chosen cell (also ?legacy@D2)
?array@D2:E3 ={1,2}              an array formula entered for a range
```

A question without a place of its own stands in column ZZ from row 1001 on, 200 rows apart: keep data above row 1000
and left of column ZZ, and give a result taller than 199 rows a place of its own.
Each question is answered where it stands, before the lines after it are read, and its cells are emptied again: a
question sees the cells filled above it and leaves nothing behind for the next.

The answers begin with a line about the asking: a hash of the questions (answers with another hash are asked anew),
Excel's version, its separators, and when it was asked (the clock `NOW` and `TODAY` are held against).

An answer is `{"q": the line, "at": the cell, "v": the value, "t": the text the cell shows, "f": the formula as Excel
shows it}`; a result of several values has `"rows"`, `"columns"` and its values row by row in `"v"`; an error value is
`{"e": "#DIV/0!"}`, an empty cell `null`; `"fl"` is the formula in Excel's own language where that differs from `"f"`,
`"older"` the formula as older versions show it where that differs, `"format"` the number format Excel gave the cell,
`"refused"` says that Excel did not take the formula.

The folders: `core` holds what the calculation itself does (values, operators, references, names, arrays, the
functions the engine began with), `classes` what each function does with a range, an array or a missing argument
where it expects one value, `names` the German names of the functions and the signs of the language, `formats`
what cells show (below), `ets` the forecasts by exponential smoothing (`FORECAST.ETS` and its kin), `lotus` what sheets
calculated by the rules of Lotus 1-2-3 give, `languages` what number formats make of tags that name a language, a
calendar or digits (`[$-411]`, `[$-2060401]`, `[$-ja-JP]`, `[DBNum1]`, `B2`) and which names `LET` may give, `info` what
`CELL` and `INFO` tell of cells and of Excel (its files use the lines about formats, alignment and protection below,
which the engine's check gives its cells too). Questions about the machine do not belong here: their answers name the
one who asked. Ask what such an answer is (`ISTEXT(INFO("directory"))`), not the answer, and `CELL("filename")` only of
a workbook that was never saved.

`edges` asks where engines part from Excel most easily: arguments left empty or given as one empty cell, functions nobody
knows, one error among others, chances, rates and dates close to their limits, what counts as money, groups without
keys, names on both sides of a colon.

`database`, `dist`, `engineering`, `financial`, `math`, `securities`, `stats` and `text` hold the functions Excel's
formula bar lists under those names, `whatif` data tables and goal seek. `xls`, `xlsb` and `ods` list the corpus workbooks
Excel saved in those formats, to which the engine's reading and writing of them is held.

## Questions about formats

The files in `formats/` ask what cells show: a value through a number format, in a column of a width, in a font, at a
zoom. `XlsxCheck formats [file or folder…]` puts them to the engine and holds what it says against Excel's answers,
without Excel; with `--gdi` it measures texts with Windows in place of the engine's own reading of the font files,
which tells a wrong rule from a width that is a pixel off.

They have more lines:

```
A1 format 0.00;[Red]-0.00        a number format as an American Excel writes it (also for a range)
A1 tryformat 0.0.0               the same for a code Excel may refuse: the cell then keeps the format it had
A1 localformat #.##0,00          a number format in the notation of the Excel that answers (a German one here)
A1 trylocalformat TT.MM.JJJJ     the same for a code it may refuse
A1 width 4.5                     the width of the cell's column, in characters of the default font
A1 font Arial 10 bold italic     the cell's font: its name and its size in points, bold or italic where the line says so
A1 align right indent 2          how the content lies in the cell: general, left, center, right, fill, justify, across
                                 or distributed, and after it `indent 2`, `shrink`, `wrap`, `rotate 45` or `stacked`
A1:C1 merge                      the cells of the range become one cell
A1 unlocked                      the cell is not locked: a protected sheet lets it be changed
A1 height 30                     the height of the cell's row in points
zoom 150                         the zoom of the sheet's window in percent
book styles.xlsx                 the first line of a file: its lines work on this workbook, which lies next to the
                                 file, in place of a new one

?show A1                         a question about a cell as the lines before it left it; nothing is entered
? =TEXT(A1,"TT.MM.JJJJ")         what TEXT makes of a cell's value with a code in Excel's own language
```

The answer to `?show` is `{"q": the line, "at": the cell, "v": its value, "t": the text it shows, "format": its number
format as an American Excel writes it, "local": the same in Excel's own language, "width": the column's width in
characters, "points": the cell's width in points (three quarters of its pixels), "font": name and size of its font}`,
and where they apply `"refused"` (Excel did not take the code tried last), `"bold"`, `"italic"`, `"zoom"`, `"align"`,
`"across"` (the width of a merged cell in points) and `"height"` (the height of a cell whose text is turned).

The check takes each kind of file its own way. A file without `book` is answered by the number formats alone: the
value in the format, fitted to the pixels and the font Excel named. A file with `book` is answered by the engine's
workbook: the engine opens the file, does the lines that give a cell a value or a format to it, says what the cell
shows and which font it has, and at the end saves the workbook, opens it again and answers the last questions once
more.

Differences that are known stand in `formats/known.tsv`: question file, line, sort of difference. A run counts them
apart and fails only for new ones; `XlsxCheck formats --known` writes the list anew. The list holds what the engine
measures on its own; with `--gdi` the entries that are a pixel's matter are gone.

## How Excel keeps typed formulas

`stored.tsv` holds what Excel writes into the file for formulas typed into cells (`XlsxCheck prefixes`, needs Excel):
a line for each function (its name, the formula Excel kept, how it kept it) and one for each formula of a list of
typed ones (`typed`, the formula, the formula Excel kept, how it kept it); "cm=1" marks a dynamic array formula.
`XlsxCheck typed` holds the engine's `SetFormulaLocal` against it, without Excel. `XlsxCheck functions` also types
each formula as Excel shows it (in Excel's language where the answers say how it reads there, else in English) and
holds what the engine then shows against Excel.

## Formulas as tokens

The files in `tokens/` hold which tokens Excel writes into the two binary formats for a formula: a line for each, with
where it stands (`cell`, `array`, `shared`, `name`, `namelocal` for a sheet's own, `cfexpression`, `cfis` and `cfvo` for
rules and their values, `dvcustom`, `dvwhole` and `dvlist` for validations), the formula as .xlsx files hold it, its
tokens in .xlsb and those in .xls ("=" for the same, "refused" for a formula it does not read, "-" where Excel left the
formula out or names the wrong thing: in .xls another link, in workbooks that use other workbooks and functions of the
former add-in side by side; in a shared formula the workbook's name for the sheet's own of that name). A token is a short word: `A1.v` a reference of the class for a value (`.r` a reference, `.a` an array),
`n:` before one kept as a distance, `i1` a number, `VSUM/2.v` a function with a varying count of arguments, `N<_xlfn.X>`
a name, `sp(0,2)` two blanks, `if(7)` and `goto(3)` the jumps around branches.

`XlsxCheck tokens ask [part of a name …]` asks Excel the ones without an answer (`--all`: every one), `XlsxCheck tokens
asked` holds the engine against them without Excel. `XlsxCheck tokens xlsb` and `XlsxCheck tokens xls` do the same with
the formulas of the workbooks Excel saved in the two formats, byte for byte.

## What Excel makes of typed texts

`entries.tsv` holds what Excel makes of texts typed into a cell and confirmed (`XlsxCheck entries`, needs Excel): one
line for each text and format the cell had before (in Excel's own notation, as a user picks it; "then:" names a text
typed into the cell first), with what the cell holds afterwards (kind and value, or the formula as `Formula2` shows
it, or "refused"), the number format the file keeps (a built-in format's number, else its code; " quoted" where the
cell's format has the mark of a text typed with an apostrophe), the format in Excel's notation, the text the cell
shows and the prefix character. Tabs, line breaks and backslashes in the fields are written as `\t`, `\n`, `\r` and
`\\`. `XlsxCheck entered` holds the engine's `Worksheet.Enter` against it, without Excel.

The answers come from Excel in German through its object model (`FormulaLocal`, `Formula2Local`), which is how
Excel takes a confirmed entry; what only its editing line does on top (taking "+1+1" for a formula, adding the
percent sign to a number typed into a cell of percentages) they do not show.

## Sorting and filtering

The files in `sort/`, `filter/`, `advanced/` and `tables/` sort and filter and ask what that left. They have more
lines (the grammar of each in full stands with `SortLine`, `FilterLine` and `AdvancedLine` in
`tools/XlsxCheck/Checks/Questions.Sorting.cs`):

```
A1:D12 sort B desc, A; header    the range sorted by keys, each a column with what it says (desc, numbers, list
                                 "Lo,Mid,Hi", fill FF0000, font 0000FF, icon 3Arrows 2), after the semicolon the
                                 options (header, noheader, guess, case, columns, classic); "Sales sort B" a table;
                                 A field "Population" goes by that field of the rich values in A
A1:F21 filter                    the sheet's AutoFilter turned on over the range; "Sales filter" a table's
A1:F21 filter 2 values "a", blank   the range's second column filtered: values, dates year 2024, "=a*" or "b?",
                                 top 3, bottom 10%, dynamic thismonth, fill FF0000, nofill, font 0000FF, autofont,
                                 icon 3Arrows 1, noicon; the number alone takes the column's filter away;
                                 1 field "Population" top 2 goes by that field of the rich values in the column
A1:F21 advanced H1:I3 copy K1 unique   the advanced filter by a criteria range (or none), in place or copying the rows
                                 kept to a cell or a row of headers, unique records alone where the line says so
showall                          the sheet's filter shown whole (ShowAllData); "showall Sales" a table's
reapply                          the filter applied again (ApplyFilter); "reapply Sales" a table's
unfilter                         the sheet's AutoFilter turned off; "unfilter Sales" a table's

?cells A1:F21                    the cells of a range: value, formula, number format, fill and font colors, note, link
?markup                          the sheet's filters and sorts as the saved file holds them
?tables                          the sheet's tables as the saved file holds them
```

The answer to `?markup` is the lines `XlsxCheck` makes of a copy Excel saved (`SortFilterMarkup`): the names Excel keeps
for filters, the sheet's mark of a filter that hides rows, the rows hidden, the sheet's autoFilter and sortState and
each table's range, autoFilter and sortState, markup without namespaces and with its attributes in order, and
`"refusedSteps"`, the lines Excel refused so far with its words; the check holds which lines the engine refused
against them.

## What rules show

`conditions/`, `filter/12-icons`, `filter/13-shown`, `sort/18-icons` and `sort/19-shown` ask what cells look like with
their rules applied, and how filters and sorts see it:

```
make condition A1:A9 duplicate fill=#FFFF00      a line of the scripts of "Making and formatting workbooks" done to the
                                 sheet: a rule, a format, a style
?looks A1:A9                     what each cell shows (Range.DisplayFormat): its fill, the font's color where it is not
                                 black, bold, italic and struck out
```

## Rich values

The files in `rich/` ask about entities with fields, pictures, links, numbers with a format of their own and errors
that say more than their name: what formulas make of them (`FIELDVALUE`, `=A1.Population`, `IMAGE`), what cells show,
how they are sorted, filtered, filled, replaced, chosen and completed. Their workbooks were made by hand after
[MS-XLSX], since Excel makes such values only with a service's help; they hold their pictures under addresses of the
domain `example.invalid`, so that nothing is fetched. In the answers `"rich"` is the text a cell shows whose value is
such a one, beside the error that stands for it (`"v"`).

## Editing cells

The files in `fill/`, `replace/`, `dedupe/`, `split/`, `subtotal/`, `tables/` and `taken/` do to a sheet what Excel's
commands do and ask with `?cells` and `?tables` what that left. A line says the operation and its words (`OperationLine`):

```
A1:A3 op fill A1:A12 series      the cells filled over a range, as with the fill handle: default, copy, series, formats,
                                 values, days, weekdays, months, years, linear or growth
A1:A12 op filldown               the first line copied to the others (also fillup, fillleft, fillright)
A1:A12 op series columns growth step 2 stop 100      a series from the first cells
A1:C9 op replace "x" "y" whole case                  every "x" in the cells becomes "y"
A1:C9 op dedupe 1,2 header       rows alike in the columns named taken out, but for the first
A1:A9 op split D1 ";"            the texts of a column split into columns from D1 on
A1:D9 op subtotal 1 sum 3,4      a subtotal of columns 3 and 4 behind each change in column 1 (unsubtotal)
Sales op resize A1:D9            a table takes another range (also unlist, delete, rename, totals, total, headers,
                                 addrow, delrow, addcolumn, delcolumn)
A9 op type "x"                   a text typed into a cell, as `Range.FormulaLocal` takes it
```

`taken/` asks which number format, and which look of a link, a typed formula brings along from the cells it names and
the functions it calls.

Rows, columns, cells and sheets put in, taken out, moved and copied are asked about in `edits.tsv` (`XlsxCheck edits`),
in small workbooks of our own and in a choice of the corpus: the formulas, names, conditions, validations, tables and
drawings each edit changes. `XlsxCheck edited` holds the engine against it, `XlsxCheck undo` takes every edit back.

## Filling by example

`flashfill/` asks what Flash Fill (Range.FlashFill) makes of small tables. A table is written as its rows, a question
begins with `?`, Excel's answer behind it with `>`, what the engine answers otherwise and is known to with `!`:

```
== people                        a table begins
| John Smith | |                 a row; a number, TRUE, =formula, d:2003-01-02 a day, 'text a text that reads as something
                                 else, ~text what a user of a German Excel types, \s a blank, \n a line break, \b a bar
A1:A4 format 0.0%                what is done to the sheet: format, hide, table, merge, set, clear, flash
? B1=John | B2=Ann               cells typed first, then their whole column is asked for
? B2:B4                          the cells asked for; ? alone is the last column
> B3=Peter | B4=Mary {0.00}      what was filled in, with the cells' number formats
> refused                        error 1004
```

`XlsxCheck flashfill` holds the engine against the answers, `flashfill ask` puts the questions without one to Excel, and
`flashfill --known` notes the differences there are. What Flash Fill leaves in files is asked by `make/50-flash-fill`.

## Where a sheet leads

`places/` asks what a program needs at the keyboard:

```
?region B3                       the cells around a cell (Ctrl+A)
?end B3 right                    where Ctrl and an arrow key go: left, right, up or down
?special A1:F9 blanks            the cells of a kind, as "Go To Special" finds them: blanks, visible, constants, formulas;
                                 numbers, texts, logicals, errors among the constants, formula-numbers and so on
                                 among the formulas
?complete A7 "Ap"                what a typed text is completed to from the entries of its column
?valid B2                        whether a cell's value is one its validation allows
```

## Formulas with cells named by numbers

`r1c1/` holds how Excel reads and writes formulas that name cells by numbers (R1C1, in German Z1S1), one question a line,
columns separated by tabs (`XlsxCheck r1c1 ask` puts them to Excel, `XlsxCheck r1c1` holds the engine against the
answers):

```
formulas.tsv     cell, Formula2, Formula2R1C1, Formula2R1C1Local: some thousands of the formulas of all other questions,
                 chosen by `r1c1 collect`; the engine writes each in both languages and reads them back
typed.tsv        member, cell, the text put into it; Formula2, Formula2Local, Formula2R1C1, Formula2R1C1Local and the value
                 the cell has then, or "refused"
sheets.tsv       the same in a workbook whose sheets have names that begin with a digit or read as something else (2024, R,
                 Z1S1, TRUE, A1), typed without quotes
fields.tsv       the same for the fields of values, =A1.Name
names.tsv        texts taken for names: the name, and "refused" or how Excel keeps it
refers.tsv       formulas of names put in by each member of Name, as the four members show them from three active cells
converted.tsv    Application.ConvertFormula: the formula, from and to which style, ToAbsolute, RelativeTo, the answer
addresses.tsv    Range.Address in both styles
known.tsv        questions the engine answers otherwise and why that stays so; a run counts them apart
```

## Cells that fail Excel's error checks

`errorchecks/` holds small sheets and which of its error checks Excel says their cells fail (`Range.Errors`). A sheet
begins with `== name`; its lines are done one after the other:

```
A1 5                 what cells hold: a number, TRUE, "text", '5 (typed with an apostrophe), =formula ($here is the sheet's name)
A1 old =A1:A3        a formula put in by Range.Formula; also: array (FormulaArray), typed (FormulaLocal, in German)
A1 number 0.00       a number format; also: locked 0, hide (rows as 9:9), merge, clear, delete, insert, protect
A1 list a,b          a validation by a list; "valid 1|3|=$E$5" one by type, operator and limits (Excel's numbers);
                     "noblank" turns its choice to ignore blank cells off
A1:B9 table Sales    a table
total name =$A$1     a name
A1 ignore 3          a check ignored
? A1:C9              the cells asked about
> C3:5,7 C5:1        the answer: cells and the checks they fail (1 to 10, in the order of XlErrorChecks; 11 stands for
                     a value the cell's validation does not allow, Validation.Value); "refused:B4" is a line Excel did not take
~ B4:8 why           a difference that is known and stays: a cell and a check, or a line only Excel refuses
```

`XlsxCheck errorchecks ask` puts them to Excel, `XlsxCheck errorchecks` holds `Worksheet.ErrorChecks` and `Accepts`
against the answers.

## Making and formatting workbooks

The scripts in `make/` hold what the public interface does to a workbook against what Excel does: each block (a line
`== name`) is a new workbook with the sheets Sheet1 and Sheet2, and each of its lines one operation, with the words
of `MakeEngine.Apply`:

```
== borders and a merged cell
border A1:C3 outline medium color=#FF0000
merge A1:C1
sheet Sheet2                     the lines after it work on the sheet "Sheet2"
format B2 bold=1 fill=theme:4:0.4 number="0.00"
```

`XlsxCheck make [file…] [--redo]` has Excel do them (it asks for blocks that are new or changed) and keeps beside the
script what the file Excel saves says (`.answers`: its facts in a canonical form, see `MakeFacts`, and `refused` for a
line Excel does not take). `XlsxCheck made` does the same lines through the engine and compares the facts, without
Excel. `XlsxCheck reopened` has Excel open and save the engine's workbooks, which have to say the same afterwards.
Blocks that freeze panes are the engine's alone: an Excel without a window on screen does not freeze any, but keeps
what a file says of them.

The scripts from 11 on make charts of every kind and change them, place pictures and shapes, and fit columns and rows
to their contents (`width B auto`, `height 3 auto`). What Excel wrote into its own workbooks says more about the last:
`XlsxCheck fitted` fits every row of the corpus's workbooks and holds the heights against those in the files (on
2026-12-23: 95,888 of 95,969 rows of 819 workbooks as Excel; most of the others stand in files another program wrote
in Excel's name). The later ones make sparklines, change the theme, change the default font with the widths that follow
it, set document properties, and give cells formats and fonts their column has no room for. Those numbered 24 say how a
workbook is calculated and what it says of itself, link it to other workbooks (which stand in a folder of their own while
Excel is asked) and type formulas as Lotus 1-2-3 had them; their words are in `Make/CalcWords.cs`, `Make/LinkWords.cs` and
`Make/LotusWords.cs`. Script 25 makes and sets form controls, 26 groups objects, takes texts from cells and gives objects macros
and links (`Make/ControlWords.cs`). The scripts 34 to 36 take the rules of conditional formats one by one, make a workbook's own
styles for tables and pivot tables, ask which formats a table gives its new rows, and how a file is shared; their words are in
`Make/OwnWords.cs`. Script p34 does the same to the rules of a pivot table.
Script 29 makes check boxes in cells and does to these what users do; its words (`boxes B2:B5`,
`rows-insert 3 2` and so on) are in `Make/CheckBoxWords.cs`.

## Pivot tables

`pivot/` holds pivot tables Excel made by scripts (`XlsxCheck pivottruth own`) and those of the corpus it refreshed
(`corpus`): what their fields, items and cells are, and what `GETPIVOTDATA` finds. `XlsxCheck pivot` holds the engine
against them in five parts: the model it reads, the cells it lays out, refreshing, making the same tables through the
public interface, and `GETPIVOTDATA`.

## Digital signatures

`signatures.tsv` holds what Excel says of workbooks the checks make and sign themselves (`Signed/SignatureCases`), each with
something of its own: another hash or kind of key, a part changed, added or left out, a certificate that has run out. A line is
a signature: the case, the verdicts on the content and on the certificate, who signed, who gave the certificate, the text on the
line, the comment. `signatures-links.tsv` holds which relationships have to be signed: the type, the part that has one, the
verdict with it signed and with it left out. `signatures-kinds.tsv` holds which relationships may be put into a file that is
signed already: the type, the content type of the part it leads to, and `error` for one that has to be signed.
`signatures-letters.tsv` holds the letters a content type has to be written in within a signature: the type, the verdict where
the signature writes it so and the file in other letters, and, where that is not `valid`, the verdict where both write it so.
Word, PowerPoint and Excel (16.0.20625) were asked about each of them and had the same answer every time. `XlsxCheck
signatures-truth [case…]`, `XlsxCheck signatures-truth links` and `XlsxCheck signatures-truth kinds` ask Excel, `XlsxCheck
signatures-truth files <folder>` about workbooks signed elsewhere; `XlsxCheck small signatures` holds the engine against the
answers.

## The history of a shared workbook

The scripts in `history/` change a shared workbook as several users do and ask what its history says then. A block begins
with a workbook of two sheets: `Data` with 1 to 12 in A1:A12, t1 to t12 in B1:B12, `=A5*2` in C2 and `=SUM(A4:A6)` in C3,
and `More` with `=Data!A5+1` in A1. Its lines are those of `make/` and `sheet`, `set`, `enter`, `clear`, `array`, `insert`,
`delete`, `move`, `add-sheet`, `rename` and others (`HistoryEngine.Do`):

```
== row, moved out
name Total =Data!$A$1:$A$5       what stands before the first user is done before the workbook is shared
by Ann                           the lines after it are Ann's; the workbook is saved at the end of them
insert 5:5
set A5 1
by Ben
open                             closes the workbook and opens it again: Excel remembers more of what was done in it than the file
move A5 F9
? list                           a question: the changes as Excel's sheet "History" lists them
? reject who=Ann ; open ; list   commands on a copy one after the other: list, accept and reject, for a part of the changes
                                 with when=review, when=saved, when=turn2 (from the day on the second user saved it), who=Ann,
                                 where=A1:A9 (of the sheet that is shown; "sheet More" shows another) or where=More!A1; "open"
                                 opens the saved workbook anew
! cell name Total\t=1            what the engine says otherwise of the question above it, and why in a comment: the fact that
                                 stands in place of Excel's with the same beginning up to the tab, or is there as well; without
                                 a tab Excel's is left out. "! - log" leaves out all facts that begin so, "! + log …" has one
                                 in their place
```

`XlsxCheck history-truth [block…]` asks Excel about blocks that are new or changed (`--redo` about all) and keeps its answers
beside the script (`.answers`): what each user's save wrote into the logs, what the cells hold otherwise, the lines of each list.
Excel writes the name of its own user into the history; the answers have the users of the script, whose saves are a day apart
within the last three weeks (Excel drops older ones), and "Zoe" for the one who asks. Of a block that is about formats the cells say as
well how a certain number looks in them, whether they are bold or italic, and their fill. Excel lays out its lists for the
default printer: as long as that does not answer no list is asked for.

`XlsxCheck small history` holds the engine against them, twice for each question: on the history the engine wrote for the same
changes and on the one Excel wrote. Not held against each other are changes of formats and notes, which Excel logs without
listing them, what the formats in a log consist of, and the references a rejection says it gave back (the cells show them).
The formats of `07-looks` are merged into a copy instead, by the engine's history and by Excel's: both times the cells have to
look as they do where they were formatted.
`XlsxCheck history-truth --engine` has Excel answer the questions on the engine's workbooks, which it has to open without
repairing them.

## Pages and pictures of the screen

The workbooks in `../print` are printed by Excel into PDF files (`XlsxCheck print-reference`), those in `../view` shown in
its window at four zooms (`XlsxCheck view-reference`); `XlsxCheck print` and `XlsxCheck view` hold the engine's pages and
windows against them. The PDF files and pictures are not versioned: they are made again where Excel is.

## The formula language of Power Query

The files in `m/` ask for the values of expressions in M. Their lines are others:

```
# a comment
six := List.Transform({0..5}, each _ * 7)     a name the questions of the file may use
query One = Two + 1                           a query of the workbook: in a file that has some, every question is a query
                                              too, so that it sees the others as those of a workbook do

? List.Sum({1, 2})                            a question: the value of an expression
? let a = 1
  in a + 1                                    lines that are indented go on with the one before
?! let f = () => @f() in f()                  a question that may end the evaluation it is part of: it is asked on its own
```

Excel evaluates them as queries and writes down what came out; the engine writes with the same function, itself in M
(`MashupQuestions.Describe`): the value with its type and its metadata, and of an error the reason and the detail. The
message of an error is left out: Excel's are German here, the engine's its own. The answers stand beside each file
(`.answers`), after a line that says when it was asked, which is the clock the engine is given.

`XlsxCheck m [file…]` holds the engine against the answers, without Excel; `--list` names what differs. `XlsxCheck m ask
[file…]` asks Excel for those that are missing (`--redo` for all), `XlsxCheck m try file…` prints what Excel says and
keeps nothing. Differences there is a reason for stand in `m/known.tsv`: the file, the question and the reason.

Ask what any day answers alike: whether `Date.From(DateTime.FromText("10:12"))` is today, not which day it is.
`regions.txt` asks 56 regions how they write numbers and dates; the table of all 605 (`mashupRegions.bin`) was made from
the same question. The last section of `dates.txt` has 81 regions read what they write. Asked of all, the engine reads and
refuses what Excel does in 31 ways of writing a date, but for a few in twelve small languages (Dzongkha, Lao, Maltese,
Yiddish …), where it also reads long dates that Excel refuses. `alphabets.txt` has words sorted in 81 regions: by their
alphabets, by what accents weigh, by scripts, by the letters of Arabic, Hebrew, Thai and the kana, by signs that are made
of letters. The cells of a workbook order words the same way (`core/41-accents.txt`). Asked of all, what stands elsewhere
in Excel are rare letters of the Latin and the Cyrillic alphabet, a few letters in the languages of the Sami, in Romansh
and in Uyghur, and in Japanese, Korean and Chinese the syllables of Hangul, which Windows puts between the characters.
The examples of Microsoft's documentation are not here, being its text.

## Programs in VBA

Each `.bas` file in `vba/` holds functions without arguments; what one returns, a line for each thing it noted, is the
answer, kept beside the file as `.answers`. `'== Name` begins a module of that name, `'== Name class` a class module; a
file without `Show` gets `_helpers.bas` beside its own modules, which writes a value with a sign for its type (`I5` an
Integer, `$5` a text, `E13` error 13).

A file that begins with `' Compiled one by one` asks which programs compile: each module is a program of its own, with
those whose names begin with its name and `_`, and what Excel refuses answers with the words of its message. The
engine's messages are its own; which of them mean the same is in `tools/XlsxCheck/Vba/CompileMessages.cs`. The files in
`vba/vbaexcel1` are about Excel's objects, those in `vba/vbaforms` about dialogs, whose mouse and keys `Hands` works;
both are asked in a workbook. `vba/vbacommands` asks what commands of the menus do that macros can give: the arrows of
formula auditing, names put into formulas, texts broken over rows.

`XlsxCheck vba [part of a name…]` holds the engine against the answers, without Excel (`--all` shows every difference);
`XlsxCheck vba-ask [file…]` asks Excel for those that are missing or changed. `XlsxCheck vba-run file.bas Function…`
prints what Excel says and keeps nothing. Excel itself falls over at a few programs of `11-*`; the engine refuses or runs
them. What the messages of a run say is Excel's in German and the engine's in English: only the numbers are compared.

`vba/lines` holds lines as someone types them (`.bas`) and as Excel saves them (`.saved`), after its editor has written
them anew: `XlsxCheck vba-lines [editor|editor2]`. `XlsxCheck vba-parse projects|docs` reads every module of the
workbooks, documents and decks in the collections, and the code in Microsoft's documentation where that is on the
machine; `XlsxCheck vba-speed` shows how long loops, calls, texts and objects take.

## The language of data models

The files in `dax/` ask for values and tables in DAX, over one of the models in `dax/models`: tables with their types
and rows, relationships, columns and measures with their formulas. Their lines are others:

```
# a comment
model star                       the model all questions of the file are put to (models/star.txt)
define MEASURE Sales[x] = 1      stands before each question after it, in one DEFINE; "define" alone ends that

= SUM(Sales[Amount])             a question: a value
? VALUES(Products[Color])        a table; its rows count in any order
! DEFINE … EVALUATE …            a whole query, whose rows count in their order if it has an ORDER BY
  ORDER BY [x]                   lines that are indented go on with the one before
```

The answers stand beside each file (`.answers`): values with their type, tables with the types of their columns and
their rows, for errors whether ISERROR catches them (`error value`) or not (`error formula`). `XlsxCheck dax [word…]`
holds the engine against them, without Excel, in all files whose names have one of the words; `--list` names what
differs, `--twice` also calculates every question row by row and cell by cell. `XlsxCheck dax ask [word…]` makes a
workbook of the model and asks Excel for the answers that are missing. `dax mix` puts formulas together by chance, `dax
rename` gives everything in the models other names. What Excel's engine does not know yet counts as newer: the steps of
`XlsxCheck small` whose names begin with dax check it by its documentation.

Two formulas end Excel and are not here: `DETAILROWS([Total])`, and `FILTER(TOPN(3, ALL(Sales), AVERAGEX(ALLSELECTED(
Products[Price]), COUNTROWS(VALUES(Products[Color]))), ASC), ISBLANK(-[Pieces sold]))`.

`XlsxCheck` without a command lists all checks.

## Cubes over a data model

The files in `cube/` ask for members, sets and whole queries in MDX and for cube functions, over one of the models in
`cube/models`, whose tables, relationships and measures are described as those of `dax/models`:

```
model shop                       the model all questions are put to
= [Products].[Color].&[Red].Name a value
? [Products].[Color].Members     a set
! SELECT {[Measures].[Total]} ON COLUMNS FROM [Model]
                                 a whole query: its axes and cells
B2 =CUBEVALUE(V,A1)              a formula in a cell of the workbook with the model; V stands for the connection's name
---                              the formulas from here on are asked in another workbook
otherwise: reason                the engine is meant to answer the next question in another way
```

`XlsxCheck cube [name…]` holds the engine against Excel's answers, without Excel; `--list` names what differs, `XlsxCheck
cube ask [name…]` asks Excel for the answers that are missing. `cube/sheets.txt` holds columns of cells and what Excel's
data model makes of them (their type and values), which `XlsxCheck cube sheets` checks.

## Values from outside

The files in `live/` ask what formulas give whose values come from other programs and from the web (RTD, DDE links, WEBSERVICE)
while nobody answers: no server is registered, no other program is started, and the addresses lead nowhere. What a formula with
the first part of a link left out gives (`=|topic!item`) is not asked: Excel puts in the program of the link that was made last. How such
formulas and their last values stand in files is in `make/60-live.txt`.

IMPORTTEXT and IMPORTCSV read the files in `live/files`. Questions name their folder `{files}`, for a path of the machine that asks has
no place in them. The files end in `.csv` and `.tsv`: every `.txt` here holds questions.

Python in cells is not asked at all, for Excel sends the code to a service of Microsoft's. What its formulas look like to a user was read
from files the engine wrote, opened without calculating (`XlsxCheck ask --still`): `=PY("…",0)` with the code in quotes, the references in it
in the user's language; objects show the name of their class, or their value where the file gives one; an error shows #PYTHON! where the number
behind it is 1 to 5.
