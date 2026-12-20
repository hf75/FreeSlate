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
table Sales = A10:C13            a table over the range, its first row the headers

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
where it expects one value, `names` the German names of the functions and the signs of the language. Questions about
the machine (`INFO("directory")`, `CELL("filename")`) do not belong here: their answers name the one who asked.
