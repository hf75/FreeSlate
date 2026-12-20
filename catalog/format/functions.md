# Worksheet functions

Function names are plain text inside formulas (`x:f`, defined names, conditional formats, data validation),
so the schemas do not show them. This list is read from the specification text; nothing in it is typed by hand.
Full detail (every parameter rule, both argument counts where the sources differ): [functions.json](functions.json)

| Source | Section | Used for |
|---|---|---|
| ECMA-376 Part 1 | §18.17.7 | one section per function: name, section, page, syntax; the table of categories |
| [MS-XLSX] | §2.2.3 | table of future functions: the name as it is stored, with its prefix |
| [MS-XLSX] | §2.2.2 | formula grammar: lists of function and command names, one parameter rule per call with the argument counts |

## At a glance

| | Count |
|---|---:|
| Worksheet functions | 527 |
| defined in ECMA-376 Part 1 §18.17.7 | 356 |
| known from [MS-XLSX] only | 171 |
| stored without prefix | 370 |
| stored with `_xlfn.` | 154 |
| stored with `_xlfn._xlws.` | 3 |
| with argument counts | 527 |
| Macro sheet functions (Excel 4 macros) | 109 |
| Macro sheet commands (Excel 4 macros) | 395 |

## Categories

The categories of the table in ECMA-376 Part 1 §18.17.7. [MS-XLSX] gives its functions none.

| Category | Functions |
|---|---:|
| Cube | 7 |
| Database | 12 |
| Date and Time | 23 |
| Engineering | 39 |
| Financial | 53 |
| Information | 17 |
| Logical | 7 |
| Lookup and Reference | 18 |
| Math and Trig | 62 |
| Statistical | 83 |
| Text and Data | 34 |
| (none stated) | 172 |

## What the specifications do not state

- A category for the functions [MS-XLSX] adds: only the table in ECMA-376 Part 1 §18.17.7 has categories.
- The Office version a function came with: [MS-XLSX] lists the future functions without one.
- A description of the functions [MS-XLSX] adds: it gives their names and, in the grammar, their argument counts, nothing about what they compute.
- Argument names and types of the macro sheet functions and commands: the grammar only counts their arguments.
- A maximum for functions whose ECMA-376 syntax ends in an argument list: the limit is in the grammar's parameter rules.
- Whether the lists are complete: a function that Excel stores but none of the three sources names is not in this inventory, and neither is a function newer than this edition of [MS-XLSX].
- Whether Excel accepts exactly the argument counts of the grammar: they are recorded as written.

## Findings

Where the sources contradict each other or themselves. Each is a point to settle by measuring Excel.

- ECMA-376 Part 1 §18.17.7: the category table refers to §18.17.7.90 for DISC, the function is defined in §18.17.7.91.
- ECMA-376 Part 1 §18.17.7: the category table refers to §18.17.7.330 for TRUE, the function is defined in §18.17.7.331.
- ECMA-376 Part 1 §18.17.7: 1 functions have a section but no entry in the category table: USDOLLAR.
- [MS-XLSX]: the grammar rule future-function-call refers to forecast-ets—seasonality-params; read as forecast-ets-seasonality-params, which is defined.
- [MS-XLSX] §2.2.2: 1 parameter rules list more or fewer arguments than their commas separate; the arguments listed are counted: let-params (3 to 253 listed, commas for 3 to 128).
- [MS-XLSX] §2.2.2: the grammar has no call rule for 1 functions of ECMA-376 Part 1 §18.17.7: JIS.
- [MS-XLSX]: the grammar of §2.2.2 knows 16 worksheet functions that neither the table in §2.2.3 nor ECMA-376 Part 1 §18.17.7 has: DATESTRING, DBCS, ISTHAIDIGIT, NUMBERSTRING, ROUNDBAHTDOWN, ROUNDBAHTUP, SERIES, THAIDAYOFWEEK, THAIDIGIT, THAIMONTHOFYEAR, THAINUMSOUND, THAINUMSTRING, THAISTRINGLENGTH, THAIYEAR, _xlfn.COPILOT, _xlfn.LONGTEXT.
- [MS-XLSX]: 11 names of the table in §2.2.3 are spelled with another prefix, or none, in the grammar of §2.2.2; the table is used: _xlfn.CONCAT, _xlfn.FORECAST.ETS, _xlfn.FORECAST.ETS.CONFINT, _xlfn.FORECAST.ETS.SEASONALITY, _xlfn.FORECAST.ETS.STAT, _xlfn.FORECAST.LINEAR, _xlfn.IFS, _xlfn.MAXIFS, _xlfn.MINIFS, _xlfn.SWITCH, _xlfn.TEXTJOIN.
- [MS-XLSX] §2.2.3: 4 future functions have a section in ECMA-376 Part 1 §18.17.7 as well: ECMA.CEILING, ISO.CEILING, NETWORKDAYS.INTL, WORKDAY.INTL.
- [MS-XLSX] §2.2.2: 1 worksheet functions have more than one parameter rule; the counts span all of them: IF.
- Argument counts: for 12 functions the ECMA-376 syntax and the grammar of [MS-XLSX] §2.2.2 state different counts (both are recorded): ACCRINT, COUNTIFS, CUBEMEMBER, CUBEVALUE, FINDB, GETPIVOTDATA, IF, INDEX, IPMT, ISO.CEILING, RIGHTB, ROMAN.
- [MS-XLSX] §2.2.2: 4 names of function-list have no call rule: GET.FIELD, GET.ITEM, GET.VIEW, SPREADBASE.DATA.FIELD.
- [MS-XLSX] §2.2.2: 2 names of command-list have no call rule: MSOCHECKS, VBAActivate.
- [MS-XLSX] §2.2.2: 1 called commands are not in command-list: VBAACTIVATE.

## Functions (527)

Arguments: the counts the formula grammar of [MS-XLSX] allows; where it has no rule, those of the ECMA-376 syntax
(`n+` then means no stated maximum). A second pair in parentheses is what the ECMA-376 syntax says when it differs.

| Function | Stored as | Category | Defined in | Arguments | Syntax (ECMA-376) |
|---|---|---|---|---|---|
| `ABS` | `ABS` | Math and Trig | §18.17.7.1 p.2084 | 1 | `ABS ( x )` |
| `ACCRINT` | `ACCRINT` | Financial | §18.17.7.2 p.2085 | 6–8 (6–7) | `ACCRINT ( issue , first-interest , settlement , rate , [ par ] , frequency [ , [ basis ] ] )` |
| `ACCRINTM` | `ACCRINTM` | Financial | §18.17.7.3 p.2087 | 4–5 | `ACCRINTM ( issue , settlement , rate , [ [ par ] [ , [ basis ] ] ] )` |
| `ACOS` | `ACOS` | Math and Trig | §18.17.7.4 p.2090 | 1 | `ACOS ( x )` |
| `ACOSH` | `ACOSH` | Math and Trig | §18.17.7.5 p.2091 | 1 | `ACOSH ( x )` |
| `ACOT` | `_xlfn.ACOT` |  | MS-XLSX §2.2.3 p.67 | 1 |  |
| `ACOTH` | `_xlfn.ACOTH` |  | MS-XLSX §2.2.3 p.67 | 1 |  |
| `ADDRESS` | `ADDRESS` | Lookup and Reference | §18.17.7.6 p.2091 | 2–5 | `ADDRESS ( row-number , col-number [ , [ ref-type ] [ , [ A1-ref-style-flag ] [ , sheet-name ] ] ] )` |
| `AGGREGATE` | `_xlfn.AGGREGATE` |  | MS-XLSX §2.2.3 p.67 | 3–254 |  |
| `AMORDEGRC` | `AMORDEGRC` | Financial | §18.17.7.7 p.2092 | 6–7 | `AMORDEGRC ( cost , date-purchased , first-period , salvage , period , rate [ , [ basis ] ] )` |
| `AMORLINC` | `AMORLINC` | Financial | §18.17.7.8 p.2095 | 6–7 | `AMORLINC ( cost , date-purchased , first-period , salvage , period , rate [ , [ basis ] ] )` |
| `AND` | `AND` | Logical | §18.17.7.9 p.2098 | 1–255 | `AND ( argument-list )` |
| `ARABIC` | `_xlfn.ARABIC` |  | MS-XLSX §2.2.3 p.67 | 1 |  |
| `AREAS` | `AREAS` | Lookup and Reference | §18.17.7.10 p.2098 | 1 | `AREAS ( reference )` |
| `ASC` | `ASC` | Text and Data | §18.17.7.11 p.2099 | 1 | `ASC ( string )` |
| `ASIN` | `ASIN` | Math and Trig | §18.17.7.12 p.2100 | 1 | `ASIN ( x )` |
| `ASINH` | `ASINH` | Math and Trig | §18.17.7.13 p.2100 | 1 | `ASINH ( x )` |
| `ATAN` | `ATAN` | Math and Trig | §18.17.7.14 p.2101 | 1 | `ATAN ( x )` |
| `ATAN2` | `ATAN2` | Math and Trig | §18.17.7.15 p.2101 | 2 | `ATAN2 ( x , y )` |
| `ATANH` | `ATANH` | Math and Trig | §18.17.7.16 p.2102 | 1 | `ATANH ( x )` |
| `AVEDEV` | `AVEDEV` | Statistical | §18.17.7.17 p.2102 | 1–255 | `AVEDEV ( argument-list )` |
| `AVERAGE` | `AVERAGE` | Statistical | §18.17.7.18 p.2103 | 1–255 | `AVERAGE ( argument-list )` |
| `AVERAGEA` | `AVERAGEA` | Statistical | §18.17.7.19 p.2104 | 1–255 | `AVERAGEA ( argument-list )` |
| `AVERAGEIF` | `AVERAGEIF` | Statistical | §18.17.7.20 p.2105 | 2–3 | `AVERAGEIF ( cell-range , selection-criteria [ , average-range ] )` |
| `AVERAGEIFS` | `AVERAGEIFS` | Statistical | §18.17.7.21 p.2106 | 3–255 | `AVERAGEIFS ( average-range , cell-range-1 , selection-criteria-1 [ , cell-range-2 , selection-criteria-2 [ , … ] ] )` |
| `BAHTTEXT` | `BAHTTEXT` | Text and Data | §18.17.7.22 p.2107 | 1 | `BAHTTEXT ( number )` |
| `BASE` | `_xlfn.BASE` |  | MS-XLSX §2.2.3 p.67 | 2–3 |  |
| `BESSELI` | `BESSELI` | Engineering | §18.17.7.23 p.2108 | 2 | `BESSELI ( x , n )` |
| `BESSELJ` | `BESSELJ` | Engineering | §18.17.7.24 p.2109 | 2 | `BESSELJ ( x , n )` |
| `BESSELK` | `BESSELK` | Engineering | §18.17.7.25 p.2110 | 2 | `BESSELK ( x , n )` |
| `BESSELY` | `BESSELY` | Engineering | §18.17.7.26 p.2110 | 2 | `BESSELY ( x , n )` |
| `BETA.DIST` | `_xlfn.BETA.DIST` |  | MS-XLSX §2.2.3 p.67 | 4–6 |  |
| `BETA.INV` | `_xlfn.BETA.INV` |  | MS-XLSX §2.2.3 p.67 | 3–5 |  |
| `BETADIST` | `BETADIST` | Statistical | §18.17.7.27 p.2111 | 3–5 | `BETADIST ( x , alpha , beta [ , [ A ] , [ B ] ] )` |
| `BETAINV` | `BETAINV` | Statistical | §18.17.7.28 p.2112 | 3–5 | `BETAINV ( probability , alpha , beta [ , [ A ] , [ B ] ] )` |
| `BIN2DEC` | `BIN2DEC` | Engineering | §18.17.7.29 p.2113 | 1 | `BIN2DEC ( number )` |
| `BIN2HEX` | `BIN2HEX` | Engineering | §18.17.7.30 p.2114 | 1–2 | `BIN2HEX ( number [ , num-hex-digits ] )` |
| `BIN2OCT` | `BIN2OCT` | Engineering | §18.17.7.31 p.2115 | 1–2 | `BIN2OCT ( number [ , num-oct-digits ] )` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST` |  | MS-XLSX §2.2.3 p.67 | 4 |  |
| `BINOM.DIST.RANGE` | `_xlfn.BINOM.DIST.RANGE` |  | MS-XLSX §2.2.3 p.67 | 3–4 |  |
| `BINOM.INV` | `_xlfn.BINOM.INV` |  | MS-XLSX §2.2.3 p.67 | 3 |  |
| `BINOMDIST` | `BINOMDIST` | Statistical | §18.17.7.32 p.2116 | 4 | `BINOMDIST ( number-successes , number-trials , success-probability , cumulative-flag )` |
| `BITAND` | `_xlfn.BITAND` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `BITLSHIFT` | `_xlfn.BITLSHIFT` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `BITOR` | `_xlfn.BITOR` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `BITRSHIFT` | `_xlfn.BITRSHIFT` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `BITXOR` | `_xlfn.BITXOR` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `BYCOL` | `_xlfn.BYCOL` |  | MS-XLSX §2.2.3 p.67 | 1–2 |  |
| `BYROW` | `_xlfn.BYROW` |  | MS-XLSX §2.2.3 p.67 | 1–2 |  |
| `CEILING` | `CEILING` | Math and Trig | §18.17.7.33 p.2117 | 2 | `CEILING ( x , significance )` |
| `CEILING.MATH` | `_xlfn.CEILING.MATH` |  | MS-XLSX §2.2.3 p.67 | 1–3 |  |
| `CEILING.PRECISE` | `_xlfn.CEILING.PRECISE` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `CELL` | `CELL` | Information | §18.17.7.34 p.2118 | 1–2 | `CELL ( category [ , reference ] )` |
| `CHAR` | `CHAR` | Text and Data | §18.17.7.35 p.2125 | 1 | `CHAR ( x )` |
| `CHIDIST` | `CHIDIST` | Statistical | §18.17.7.36 p.2125 | 2 | `CHIDIST ( x , degrees-freedom )` |
| `CHIINV` | `CHIINV` | Statistical | §18.17.7.37 p.2126 | 2 | `CHIINV ( probability , degrees-freedom )` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST` |  | MS-XLSX §2.2.3 p.67 | 3 |  |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `CHISQ.INV` | `_xlfn.CHISQ.INV` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `CHISQ.TEST` | `_xlfn.CHISQ.TEST` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `CHITEST` | `CHITEST` | Statistical | §18.17.7.38 p.2127 | 2 | `CHITEST ( actual-range , expected-range )` |
| `CHOOSE` | `CHOOSE` | Lookup and Reference | §18.17.7.39 p.2128 | 2–255 | `CHOOSE ( index , argument-list )` |
| `CHOOSECOLS` | `_xlfn.CHOOSECOLS` |  | MS-XLSX §2.2.3 p.67 | 2–254 |  |
| `CHOOSEROWS` | `_xlfn.CHOOSEROWS` |  | MS-XLSX §2.2.3 p.67 | 2–254 |  |
| `CLEAN` | `CLEAN` | Text and Data | §18.17.7.40 p.2129 | 1 | `CLEAN ( string )` |
| `CODE` | `CODE` | Text and Data | §18.17.7.41 p.2129 | 1 | `CODE ( string )` |
| `COLUMN` | `COLUMN` | Lookup and Reference | §18.17.7.42 p.2130 | 0–1 | `COLUMN ( [ reference ] )` |
| `COLUMNS` | `COLUMNS` | Lookup and Reference | §18.17.7.43 p.2131 | 1 | `COLUMNS ( array )` |
| `COMBIN` | `COMBIN` | Math and Trig | §18.17.7.44 p.2131 | 2 | `COMBIN ( number , number-chosen )` |
| `COMBINA` | `_xlfn.COMBINA` |  | MS-XLSX §2.2.3 p.67 | 2 |  |
| `COMPLEX` | `COMPLEX` | Engineering | §18.17.7.45 p.2132 | 2–3 | `COMPLEX ( real-number , imaginary-number [ , suffix ] )` |
| `CONCAT` | `_xlfn.CONCAT` |  | MS-XLSX §2.2.3 p.67 | 1–254 |  |
| `CONCATENATE` | `CONCATENATE` | Text and Data | §18.17.7.46 p.2133 | 1–255 | `CONCATENATE ( argument-list )` |
| `CONFIDENCE` | `CONFIDENCE` | Statistical | §18.17.7.47 p.2133 | 3 | `CONFIDENCE ( alpha , standard-dev , size )` |
| `CONFIDENCE.NORM` | `_xlfn.CONFIDENCE.NORM` |  | MS-XLSX §2.2.3 p.67 | 3 |  |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T` |  | MS-XLSX §2.2.3 p.67 | 3 |  |
| `CONVERT` | `CONVERT` | Engineering | §18.17.7.48 p.2134 | 3 | `CONVERT ( number , from-unit , to-unit )` |
| `COPILOT` | `_xlfn.COPILOT` |  | MS-XLSX §2.2.2 p.47 | 1–255 |  |
| `CORREL` | `CORREL` | Statistical | §18.17.7.49 p.2139 | 2 | `CORREL ( array-1 , array-2 )` |
| `COS` | `COS` | Math and Trig | §18.17.7.50 p.2140 | 1 | `COS ( x )` |
| `COSH` | `COSH` | Math and Trig | §18.17.7.51 p.2141 | 1 | `COSH ( x )` |
| `COT` | `_xlfn.COT` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `COTH` | `_xlfn.COTH` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `COUNT` | `COUNT` | Statistical | §18.17.7.52 p.2142 | 1–255 | `COUNT ( argument-list )` |
| `COUNTA` | `COUNTA` | Statistical | §18.17.7.53 p.2142 | 1–255 | `COUNTA ( argument-list )` |
| `COUNTBLANK` | `COUNTBLANK` | Statistical | §18.17.7.54 p.2143 | 1 | `COUNTBLANK ( cell-range )` |
| `COUNTIF` | `COUNTIF` | Statistical | §18.17.7.55 p.2144 | 2 | `COUNTIF ( cell-range , selection-criteria )` |
| `COUNTIFS` | `COUNTIFS` | Statistical | §18.17.7.56 p.2144 | 2–254 (3+) | `COUNTIFS ( count-range , cell-range-1 , selection-criteria-1 [ , cell-range-2 , selection-criteria-2 [ , … ] ] )` |
| `COUPDAYBS` | `COUPDAYBS` | Financial | §18.17.7.57 p.2146 | 3–4 | `COUPDAYBS ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COUPDAYS` | `COUPDAYS` | Financial | §18.17.7.58 p.2148 | 3–4 | `COUPDAYS ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COUPDAYSNC` | `COUPDAYSNC` | Financial | §18.17.7.59 p.2151 | 3–4 | `COUPDAYSNC ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COUPNCD` | `COUPNCD` | Financial | §18.17.7.60 p.2153 | 3–4 | `COUPNCD ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COUPNUM` | `COUPNUM` | Financial | §18.17.7.61 p.2156 | 3–4 | `COUPNUM ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COUPPCD` | `COUPPCD` | Financial | §18.17.7.62 p.2158 | 3–4 | `COUPPCD ( settlement , maturity , frequency [ , [ basis ] ] )` |
| `COVAR` | `COVAR` | Statistical | §18.17.7.63 p.2161 | 2 | `COVAR ( array-1 , array-2 )` |
| `COVARIANCE.P` | `_xlfn.COVARIANCE.P` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `COVARIANCE.S` | `_xlfn.COVARIANCE.S` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `CRITBINOM` | `CRITBINOM` | Statistical | §18.17.7.64 p.2162 | 3 | `CRITBINOM ( number-trials , success-probability , alpha )` |
| `CSC` | `_xlfn.CSC` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `CSCH` | `_xlfn.CSCH` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `CUBEKPIMEMBER` | `CUBEKPIMEMBER` | Cube | §18.17.7.65 p.2163 | 3–4 | `CUBEKPIMEMBER ( connection , kpi-name , kpi-property [ , [ caption ] ] )` |
| `CUBEMEMBER` | `CUBEMEMBER` | Cube | §18.17.7.66 p.2164 | 2–3 (3–4) | `CUBEMEMBER ( connection , member-expression , [ , [ caption ] ] )` |
| `CUBEMEMBERPROPERTY` | `CUBEMEMBERPROPERTY` | Cube | §18.17.7.67 p.2165 | 3 | `CUBEMEMBERPROPERTY ( connection , member-expression , property )` |
| `CUBERANKEDMEMBER` | `CUBERANKEDMEMBER` | Cube | §18.17.7.68 p.2166 | 3–4 | `CUBERANKEDMEMBER ( connection , set-expression , rank [ , caption ] ) th` |
| `CUBESET` | `CUBESET` | Cube | §18.17.7.69 p.2167 | 2–5 | `CUBESET ( connection , set-expression [ , [ caption ] [ , [ sort-order ] [ , [ sort-by ] ] ] ] )` |
| `CUBESETCOUNT` | `CUBESETCOUNT` | Cube | §18.17.7.70 p.2169 | 1 | `CUBESETCOUNT ( set )` |
| `CUBEVALUE` | `CUBEVALUE` | Cube | §18.17.7.71 p.2170 | 1–255 (2+) | `CUBEVALUE ( connection , argument-list )` |
| `CUMIPMT` | `CUMIPMT` | Financial | §18.17.7.72 p.2171 | 6 | `CUMIPMT ( rate , nper , pv , start-period , end-period , type )` |
| `CUMPRINC` | `CUMPRINC` | Financial | §18.17.7.73 p.2172 | 6 | `CUMPRINC ( rate , nper , pv , start-period , end-period , type )` |
| `DATE` | `DATE` | Date and Time | §18.17.7.74 p.2173 | 3 | `DATE ( year , month , day )` |
| `DATEDIF` | `DATEDIF` | Date and Time | §18.17.7.75 p.2174 | 3 | `DATEDIF ( start-date , end-date , unit )` |
| `DATESTRING` | `DATESTRING` |  | MS-XLSX §2.2.2 p.47 | 1 |  |
| `DATEVALUE` | `DATEVALUE` | Date and Time | §18.17.7.76 p.2176 | 1 | `DATEVALUE ( date-time-string )` |
| `DAVERAGE` | `DAVERAGE` | Database | §18.17.7.77 p.2177 | 3 | `DAVERAGE ( database , field , criteria )` |
| `DAY` | `DAY` | Date and Time | §18.17.7.78 p.2179 | 1 | `DAY ( date-value )` |
| `DAYS` | `_xlfn.DAYS` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `DAYS360` | `DAYS360` | Date and Time | §18.17.7.79 p.2180 | 2–3 | `DAYS360 ( start-date , end-date [ , method-flag ] )` |
| `DB` | `DB` | Financial | §18.17.7.80 p.2181 | 4–5 | `DB ( cost , salvage , life , period [ , [ month ] ] )` |
| `DBCS` | `DBCS` |  | MS-XLSX §2.2.2 p.47 | 1 |  |
| `DCOUNT` | `DCOUNT` | Database | §18.17.7.81 p.2183 | 3 | `DCOUNT ( database , field , criteria )` |
| `DCOUNTA` | `DCOUNTA` | Database | §18.17.7.82 p.2183 | 3 | `DCOUNTA ( database , field , criteria )` |
| `DDB` | `DDB` | Financial | §18.17.7.83 p.2184 | 4–5 | `DDB ( cost , salvage , life , period [ , factor ] )` |
| `DEC2BIN` | `DEC2BIN` | Engineering | §18.17.7.84 p.2185 | 1–2 | `DEC2BIN ( number [ , num-bin-digits ] )` |
| `DEC2HEX` | `DEC2HEX` | Engineering | §18.17.7.85 p.2186 | 1–2 | `DEC2HEX ( number [ , num-hex-digits ] )` |
| `DEC2OCT` | `DEC2OCT` | Engineering | §18.17.7.86 p.2187 | 1–2 | `DEC2OCT ( number [ , num-oct-digits ] )` |
| `DECIMAL` | `_xlfn.DECIMAL` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `DEGREES` | `DEGREES` | Math and Trig | §18.17.7.87 p.2188 | 1 | `DEGREES ( angle )` |
| `DELTA` | `DELTA` | Engineering | §18.17.7.88 p.2188 | 1–2 | `DELTA ( number-1 [ , number-2 ] )` |
| `DEVSQ` | `DEVSQ` | Statistical | §18.17.7.89 p.2189 | 1–255 | `DEVSQ ( argument-list )` |
| `DGET` | `DGET` | Database | §18.17.7.90 p.2190 | 3 | `DGET ( database , field , criteria )` |
| `DISC` | `DISC` | Financial | §18.17.7.91 p.2190 | 4–5 | `DISC ( settlement , maturity , pr , redemption [ , [ basis ] ] )` |
| `DMAX` | `DMAX` | Database | §18.17.7.92 p.2193 | 3 | `DMAX ( database , field , criteria )` |
| `DMIN` | `DMIN` | Database | §18.17.7.93 p.2194 | 3 | `DMIN ( database , field , criteria )` |
| `DOLLAR` | `DOLLAR` | Text and Data | §18.17.7.94 p.2195 | 1–2 | `DOLLAR ( number [ , num-decimal ] )` |
| `DOLLARDE` | `DOLLARDE` | Financial | §18.17.7.95 p.2196 | 2 | `DOLLARDE ( fractional-dollar , fraction )` |
| `DOLLARFR` | `DOLLARFR` | Financial | §18.17.7.96 p.2196 | 2 | `DOLLARFR ( decimal-dollar , fraction )` |
| `DPRODUCT` | `DPRODUCT` | Database | §18.17.7.97 p.2197 | 3 | `DPRODUCT ( database , field , criteria )` |
| `DROP` | `_xlfn.DROP` |  | MS-XLSX §2.2.3 p.68 | 2–3 |  |
| `DSTDEV` | `DSTDEV` | Database | §18.17.7.98 p.2198 | 3 | `DSTDEV ( database , field , criteria )` |
| `DSTDEVP` | `DSTDEVP` | Database | §18.17.7.99 p.2199 | 3 | `DSTDEVP ( database , field , criteria )` |
| `DSUM` | `DSUM` | Database | §18.17.7.100 p.2199 | 3 | `DSUM ( database , field , criteria )` |
| `DURATION` | `DURATION` | Financial | §18.17.7.101 p.2200 | 5–6 | `DURATION ( settlement , maturity , coupon , yld , frequency [ , [ basis ] ] )` |
| `DVAR` | `DVAR` | Database | §18.17.7.102 p.2203 | 3 | `DVAR ( database , field , criteria )` |
| `DVARP` | `DVARP` | Database | §18.17.7.103 p.2203 | 3 | `DVARP ( database , field , criteria )` |
| `ECMA.CEILING` | `ECMA.CEILING` | Math and Trig | §18.17.7.104 p.2204 | 2 | `ECMA.CEILING ( x , significance )` |
| `EDATE` | `EDATE` | Date and Time | §18.17.7.105 p.2205 | 2 | `EDATE ( start-date , month-offset )` |
| `EFFECT` | `EFFECT` | Financial | §18.17.7.106 p.2205 | 2 | `EFFECT ( nominal-rate , npery )` |
| `EOMONTH` | `EOMONTH` | Date and Time | §18.17.7.107 p.2206 | 2 | `EOMONTH ( start-date , month-offset )` |
| `ERF` | `ERF` | Engineering | §18.17.7.108 p.2207 | 1–2 | `ERF ( lower-bound [ , upper-bound ] )` |
| `ERF.PRECISE` | `_xlfn.ERF.PRECISE` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `ERFC` | `ERFC` | Engineering | §18.17.7.109 p.2208 | 1 | `ERFC ( lower-bound )` |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `ERROR.TYPE` | `ERROR.TYPE` | Information | §18.17.7.110 p.2209 | 1 | `ERROR.TYPE ( value )` |
| `EVEN` | `EVEN` | Math and Trig | §18.17.7.111 p.2210 | 1 | `EVEN ( x )` |
| `EXACT` | `EXACT` | Text and Data | §18.17.7.112 p.2211 | 2 | `EXACT ( string-1 , string-2 )` |
| `EXP` | `EXP` | Math and Trig | §18.17.7.113 p.2211 | 1 | `EXP ( x ) x` |
| `EXPAND` | `_xlfn.EXPAND` |  | MS-XLSX §2.2.3 p.68 | 2–4 |  |
| `EXPON.DIST` | `_xlfn.EXPON.DIST` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `EXPONDIST` | `EXPONDIST` | Statistical | §18.17.7.114 p.2212 | 3 | `EXPONDIST ( x , lambda , cumulative-flag )` |
| `F.DIST` | `_xlfn.F.DIST` |  | MS-XLSX §2.2.3 p.68 | 4 |  |
| `F.DIST.RT` | `_xlfn.F.DIST.RT` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `F.INV` | `_xlfn.F.INV` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `F.INV.RT` | `_xlfn.F.INV.RT` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `F.TEST` | `_xlfn.F.TEST` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `FACT` | `FACT` | Math and Trig | §18.17.7.115 p.2213 | 1 | `FACT ( x )` |
| `FACTDOUBLE` | `FACTDOUBLE` | Math and Trig | §18.17.7.116 p.2213 | 1 | `FACTDOUBLE ( n )` |
| `FALSE` | `FALSE` | Logical | §18.17.7.117 p.2214 | 0 | `FALSE ( )` |
| `FDIST` | `FDIST` | Statistical | §18.17.7.118 p.2215 | 3 | `FDIST ( x , degrees-freedom-1 , degrees-freedom-2 )` |
| `FIELDVALUE` | `_xlfn.FIELDVALUE` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `FILTER` | `_xlfn._xlws.FILTER` |  | MS-XLSX §2.2.3 p.66 | 3–4 |  |
| `FILTERXML` | `_xlfn.FILTERXML` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `FIND` | `FIND` | Text and Data | §18.17.7.119 p.2216 | 2–3 | `FIND ( string-1 , string-2 [ , start-pos ] )` |
| `FINDB` | `FINDB` | Text and Data | §18.17.7.120 p.2216 | 2–3 (3) | `FINDB ( string-1 , string-2 , [ start-pos ] )` |
| `FINV` | `FINV` | Statistical | §18.17.7.121 p.2217 | 3 | `FINV ( probability , degrees-freedom-1 , degrees-freedom-2 )` |
| `FISHER` | `FISHER` | Statistical | §18.17.7.122 p.2218 | 1 | `FISHER ( x )` |
| `FISHERINV` | `FISHERINV` | Statistical | §18.17.7.123 p.2219 | 1 | `FISHERINV ( y )` |
| `FIXED` | `FIXED` | Text and Data | §18.17.7.124 p.2220 | 1–3 | `FIXED ( number [ , [ num-decimal ] [ , suppress-commas-flag ] ] )` |
| `FLOOR` | `FLOOR` | Math and Trig | §18.17.7.125 p.2220 | 2 | `FLOOR ( x , significance )` |
| `FLOOR.MATH` | `_xlfn.FLOOR.MATH` |  | MS-XLSX §2.2.3 p.68 | 1–3 |  |
| `FLOOR.PRECISE` | `_xlfn.FLOOR.PRECISE` |  | MS-XLSX §2.2.3 p.68 | 2 |  |
| `FORECAST` | `FORECAST` | Statistical | §18.17.7.126 p.2221 | 3 | `FORECAST ( x , known-ys , known-xs )` |
| `FORECAST.ETS` | `_xlfn.FORECAST.ETS` |  | MS-XLSX §2.2.3 p.68 | 3–6 |  |
| `FORECAST.ETS.CONFINT` | `_xlfn.FORECAST.ETS.CONFINT` |  | MS-XLSX §2.2.3 p.68 | 3–7 |  |
| `FORECAST.ETS.SEASONALITY` | `_xlfn.FORECAST.ETS.SEASONALITY` |  | MS-XLSX §2.2.3 p.68 | 2–4 |  |
| `FORECAST.ETS.STAT` | `_xlfn.FORECAST.ETS.STAT` |  | MS-XLSX §2.2.3 p.68 | 3–6 |  |
| `FORECAST.LINEAR` | `_xlfn.FORECAST.LINEAR` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `FORMULATEXT` | `_xlfn.FORMULATEXT` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `FREQUENCY` | `FREQUENCY` | Statistical | §18.17.7.127 p.2222 | 2 | `FREQUENCY ( data-array , bins-array )` |
| `FTEST` | `FTEST` | Statistical | §18.17.7.128 p.2223 | 2 | `FTEST ( array-1 , array-2 )` |
| `FV` | `FV` | Financial | §18.17.7.129 p.2223 | 3–5 | `FV ( rate , nper , pmt [ , [ pv ] [ , [ type ] ] ] )` |
| `FVSCHEDULE` | `FVSCHEDULE` | Financial | §18.17.7.130 p.2224 | 2 | `FVSCHEDULE ( principal , schedule )` |
| `GAMMA` | `_xlfn.GAMMA` |  | MS-XLSX §2.2.3 p.68 | 1 |  |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST` |  | MS-XLSX §2.2.3 p.68 | 4 |  |
| `GAMMA.INV` | `_xlfn.GAMMA.INV` |  | MS-XLSX §2.2.3 p.68 | 3 |  |
| `GAMMADIST` | `GAMMADIST` | Statistical | §18.17.7.131 p.2225 | 4 | `GAMMADIST ( x , alpha , beta , cumulative-flag )` |
| `GAMMAINV` | `GAMMAINV` | Statistical | §18.17.7.132 p.2226 | 3 | `GAMMAINV ( probability , alpha , beta )` |
| `GAMMALN` | `GAMMALN` | Statistical | §18.17.7.133 p.2227 | 1 | `GAMMALN ( x )` |
| `GAMMALN.PRECISE` | `_xlfn.GAMMALN.PRECISE` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `GAUSS` | `_xlfn.GAUSS` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `GCD` | `GCD` | Math and Trig | §18.17.7.134 p.2228 | 1–255 | `GCD ( argument-list )` |
| `GEOMEAN` | `GEOMEAN` | Statistical | §18.17.7.135 p.2229 | 1–255 | `GEOMEAN ( argument-list )` |
| `GESTEP` | `GESTEP` | Engineering | §18.17.7.136 p.2229 | 1–2 | `GESTEP ( number [ , step ] )` |
| `GETPIVOTDATA` | `GETPIVOTDATA` | Lookup and Reference | §18.17.7.137 p.2230 | 2–254 (4+) | `GETPIVOTDATA ( data-field , pivot-table , field-1 , item-1 [ , field-2 , item-2 [ , … ] ] )` |
| `GROWTH` | `GROWTH` | Statistical | §18.17.7.138 p.2232 | 1–4 | `GROWTH ( known-ys [ , [ known-xs ] [ , [ new-xs ] [ , const-flag ] ] )` |
| `HARMEAN` | `HARMEAN` | Statistical | §18.17.7.139 p.2233 | 1–255 | `HARMEAN ( argument-list )` |
| `HEX2BIN` | `HEX2BIN` | Engineering | §18.17.7.140 p.2234 | 1–2 | `HEX2BIN ( number [ , num-bin-digits ] )` |
| `HEX2DEC` | `HEX2DEC` | Engineering | §18.17.7.141 p.2235 | 1 | `HEX2DEC ( number )` |
| `HEX2OCT` | `HEX2OCT` | Engineering | §18.17.7.142 p.2236 | 1–2 | `HEX2OCT ( number [ , num-oct-digits ] )` |
| `HLOOKUP` | `HLOOKUP` | Lookup and Reference | §18.17.7.143 p.2237 | 3–4 | `HLOOKUP ( lookup-value , table-array , row-index-num [ , [ range-lookup-flag ] ] )` |
| `HOUR` | `HOUR` | Date and Time | §18.17.7.144 p.2238 | 1 | `HOUR ( time-value )` |
| `HSTACK` | `_xlfn.HSTACK` |  | MS-XLSX §2.2.3 p.69 | 1–254 |  |
| `HYPERLINK` | `HYPERLINK` | Lookup and Reference | §18.17.7.145 p.2239 | 1–2 | `HYPERLINK ( link-location [ , [ friendly-name ] ] )` |
| `HYPGEOM.DIST` | `_xlfn.HYPGEOM.DIST` |  | MS-XLSX §2.2.3 p.69 | 5 |  |
| `HYPGEOMDIST` | `HYPGEOMDIST` | Statistical | §18.17.7.146 p.2240 | 4 | `HYPGEOMDIST ( sample-successes , number-sample , population-successes , number-population )` |
| `IF` | `IF` | Logical | §18.17.7.147 p.2241 | 1–4 (2–3) | `IF ( logical-value , [ value-if-true ] [ , [ value-if-false ] ] )` |
| `IFERROR` | `IFERROR` | Logical | §18.17.7.148 p.2242 | 2 | `IFERROR ( value , value-if-error )` |
| `IFNA` | `_xlfn.IFNA` |  | MS-XLSX §2.2.3 p.69 | 2 |  |
| `IFS` | `_xlfn.IFS` |  | MS-XLSX §2.2.3 p.69 | 2–254 |  |
| `IMABS` | `IMABS` | Engineering | §18.17.7.149 p.2243 | 1 | `IMABS ( complex-number )` |
| `IMAGINARY` | `IMAGINARY` | Engineering | §18.17.7.150 p.2244 | 1 | `IMAGINARY ( complex-number )` |
| `IMARGUMENT` | `IMARGUMENT` | Engineering | §18.17.7.151 p.2244 | 1 | `IMARGUMENT ( complex-number )` |
| `IMCONJUGATE` | `IMCONJUGATE` | Engineering | §18.17.7.152 p.2245 | 1 | `IMCONJUGATE ( complex-number )` |
| `IMCOS` | `IMCOS` | Engineering | §18.17.7.153 p.2246 | 1 | `IMCOS ( complex-number )` |
| `IMCOSH` | `_xlfn.IMCOSH` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMCOT` | `_xlfn.IMCOT` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMCSC` | `_xlfn.IMCSC` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMCSCH` | `_xlfn.IMCSCH` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMDIV` | `IMDIV` | Engineering | §18.17.7.154 p.2247 | 2 | `IMDIV ( complex-number-1 , complex-number-2 )` |
| `IMEXP` | `IMEXP` | Engineering | §18.17.7.155 p.2247 | 1 | `IMEXP ( complex-number )` |
| `IMLN` | `IMLN` | Engineering | §18.17.7.156 p.2248 | 1 | `IMLN ( complex-number )` |
| `IMLOG10` | `IMLOG10` | Engineering | §18.17.7.157 p.2249 | 1 | `IMLOG10 ( complex-number )` |
| `IMLOG2` | `IMLOG2` | Engineering | §18.17.7.158 p.2250 | 1 | `IMLOG2 ( complex-number )` |
| `IMPOWER` | `IMPOWER` | Engineering | §18.17.7.159 p.2250 | 2 | `IMPOWER ( complex-number , y )` |
| `IMPRODUCT` | `IMPRODUCT` | Engineering | §18.17.7.160 p.2251 | 1–255 | `IMPRODUCT ( argument-list )` |
| `IMREAL` | `IMREAL` | Engineering | §18.17.7.161 p.2252 | 1 | `IMREAL ( complex-number )` |
| `IMSEC` | `_xlfn.IMSEC` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMSECH` | `_xlfn.IMSECH` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMSIN` | `IMSIN` | Engineering | §18.17.7.162 p.2253 | 1 | `IMSIN ( complex-number )` |
| `IMSINH` | `_xlfn.IMSINH` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `IMSQRT` | `IMSQRT` | Engineering | §18.17.7.163 p.2254 | 1 | `IMSQRT ( complex-number )` |
| `IMSUB` | `IMSUB` | Engineering | §18.17.7.164 p.2255 | 2 | `IMSUB ( complex-number-1 , complex-number-2 )` |
| `IMSUM` | `IMSUM` | Engineering | §18.17.7.165 p.2255 | 1–255 | `IMSUM ( argument-list )` |
| `IMTAN` | `_xlfn.IMTAN` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `INDEX` | `INDEX` | Lookup and Reference | §18.17.7.166 p.2256 | 2–4 (1–4) | `array form: INDEX ( array , [ row-number ] [ , [ column-number ] ] )`<br>`reference form: INDEX ( reference [ , [ row-number ] [ , [ column-number ] [ , [ area-number ] ] ] ] )` |
| `INDIRECT` | `INDIRECT` | Lookup and Reference | §18.17.7.167 p.2258 | 1–2 | `INDIRECT ( ref-text [ , [ A1-ref-style-flag ] ] )` |
| `INFO` | `INFO` | Information | §18.17.7.168 p.2259 | 1 | `INFO ( category )` |
| `INT` | `INT` | Math and Trig | §18.17.7.169 p.2261 | 1 | `INT ( x )` |
| `INTERCEPT` | `INTERCEPT` | Statistical | §18.17.7.170 p.2261 | 2 | `INTERCEPT ( known-ys , known-xs )` |
| `INTRATE` | `INTRATE` | Financial | §18.17.7.171 p.2262 | 4–5 | `INTRATE ( settlement , maturity , investment , redemption [ , [ basis ] ] )` |
| `IPMT` | `IPMT` | Financial | §18.17.7.172 p.2265 | 4–6 (5–6) | `IPMT ( rate , per , nper , pv , [ fv ] [ , [ type ] ] )` |
| `IRR` | `IRR` | Financial | §18.17.7.173 p.2266 | 1–2 | `IRR ( values [ , [ guess ] ] )` |
| `ISBLANK` | `ISBLANK` | Information | §18.17.7.174 p.2267 | 1 | `ISBLANK ( value )` |
| `ISERR` | `ISERR` | Information | §18.17.7.175 p.2267 | 1 | `ISERR ( value )` |
| `ISERROR` | `ISERROR` | Information | §18.17.7.176 p.2268 | 1 | `ISERROR ( value )` |
| `ISEVEN` | `ISEVEN` | Information | §18.17.7.177 p.2268 | 1 | `ISEVEN ( value )` |
| `ISFORMULA` | `_xlfn.ISFORMULA` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `ISLOGICAL` | `ISLOGICAL` | Information | §18.17.7.178 p.2269 | 1 | `ISLOGICAL ( value )` |
| `ISNA` | `ISNA` | Information | §18.17.7.179 p.2269 | 1 | `ISNA ( value )` |
| `ISNONTEXT` | `ISNONTEXT` | Information | §18.17.7.180 p.2270 | 1 | `ISNONTEXT ( value )` |
| `ISNUMBER` | `ISNUMBER` | Information | §18.17.7.181 p.2271 | 1 | `ISNUMBER ( value )` |
| `ISO.CEILING` | `ISO.CEILING` | Math and Trig | §18.17.7.182 p.2271 | 1–2 (2) | `ISO.CEILING ( x , [ significance ] )` |
| `ISODD` | `ISODD` | Information | §18.17.7.183 p.2272 | 1 | `ISODD ( value )` |
| `ISOMITTED` | `_xlfn.ISOMITTED` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `ISOWEEKNUM` | `_xlfn.ISOWEEKNUM` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `ISPMT` | `ISPMT` | Financial | §18.17.7.184 p.2272 | 4 | `ISPMT ( rate , per , nper , pv )` |
| `ISREF` | `ISREF` | Information | §18.17.7.185 p.2273 | 1 | `ISREF ( value )` |
| `ISTEXT` | `ISTEXT` | Information | §18.17.7.186 p.2274 | 1 | `ISTEXT ( value )` |
| `ISTHAIDIGIT` | `ISTHAIDIGIT` |  | MS-XLSX §2.2.2 p.50 | 1 |  |
| `JIS` | `JIS` | Text and Data | §18.17.7.187 p.2274 | 1 | `JIS ( string )` |
| `KURT` | `KURT` | Statistical | §18.17.7.188 p.2275 | 1–255 | `KURT ( argument-list )` |
| `LAMBDA` | `_xlfn.LAMBDA` |  | MS-XLSX §2.2.3 p.69 | 1–253 |  |
| `LARGE` | `LARGE` | Statistical | §18.17.7.189 p.2276 | 2 | `LARGE ( array , k ) th` |
| `LCM` | `LCM` | Math and Trig | §18.17.7.190 p.2276 | 1–255 | `LCM ( argument-list )` |
| `LEFT` | `LEFT` | Text and Data | §18.17.7.191 p.2277 | 1–2 | `LEFT ( string [ , number-chars ] )` |
| `LEFTB` | `LEFTB` | Text and Data | §18.17.7.192 p.2278 | 1–2 | `LEFTB ( string [ , number-bytes ] )` |
| `LEN` | `LEN` | Text and Data | §18.17.7.193 p.2278 | 1 | `LEN ( string )` |
| `LENB` | `LENB` | Text and Data | §18.17.7.194 p.2279 | 1 | `LENB ( string )` |
| `LET` | `_xlfn.LET` |  | MS-XLSX §2.2.3 p.69 | 3–253 |  |
| `LINEST` | `LINEST` | Statistical | §18.17.7.195 p.2279 | 1–4 | `LINEST ( known-ys [ , [ known-xs ] [ , [ const-flag ] [ , stats-flag ] ] )` |
| `LN` | `LN` | Math and Trig | §18.17.7.196 p.2282 | 1 | `LN ( x )` |
| `LOG` | `LOG` | Math and Trig | §18.17.7.197 p.2282 | 1–2 | `LOG ( x [ , base ] )` |
| `LOG10` | `LOG10` | Math and Trig | §18.17.7.198 p.2283 | 1 | `LOG10 ( x )` |
| `LOGEST` | `LOGEST` | Statistical | §18.17.7.199 p.2283 | 1–4 | `LOGEST ( known-ys [ , [ known-xs ] [ , [ const-flag ] [ , stats-flag ] ] )` |
| `LOGINV` | `LOGINV` | Statistical | §18.17.7.200 p.2285 | 3 | `LOGINV ( probability , mean , standard-dev )` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST` |  | MS-XLSX §2.2.3 p.69 | 4 |  |
| `LOGNORM.INV` | `_xlfn.LOGNORM.INV` |  | MS-XLSX §2.2.3 p.69 | 3 |  |
| `LOGNORMDIST` | `LOGNORMDIST` | Statistical | §18.17.7.201 p.2286 | 3 | `LOGNORMDIST ( x , mean , standard-dev )` |
| `LONGTEXT` | `_xlfn.LONGTEXT` |  | MS-XLSX §2.2.2 p.50 | 2–17 |  |
| `LOOKUP` | `LOOKUP` | Lookup and Reference | §18.17.7.202 p.2287 | 2–3 | `vector form: LOOKUP ( lookup-value , lookup-vector , result-vector )`<br>`array form: LOOKUP ( lookup-value , array )` |
| `LOWER` | `LOWER` | Text and Data | §18.17.7.203 p.2289 | 1 | `LOWER ( string )` |
| `MAKEARRAY` | `_xlfn.MAKEARRAY` |  | MS-XLSX §2.2.3 p.69 | 3 |  |
| `MAP` | `_xlfn.MAP` |  | MS-XLSX §2.2.3 p.69 | 3–253 |  |
| `MATCH` | `MATCH` | Lookup and Reference | §18.17.7.204 p.2289 | 2–3 | `MATCH ( lookup-value , lookup-array [ , [ match-type ] ] )` |
| `MAX` | `MAX` | Statistical | §18.17.7.205 p.2290 | 1–255 | `MAX ( argument-list )` |
| `MAXA` | `MAXA` | Statistical | §18.17.7.206 p.2291 | 1–255 | `MAXA ( argument-list )` |
| `MAXIFS` | `_xlfn.MAXIFS` |  | MS-XLSX §2.2.3 p.69 | 3–253 |  |
| `MDETERM` | `MDETERM` | Math and Trig | §18.17.7.207 p.2292 | 1 | `MDETERM ( array )` |
| `MDURATION` | `MDURATION` | Financial | §18.17.7.208 p.2293 | 5–6 | `MDURATION ( settlement , maturity , coupon , yld , frequency [ , [ basis ] ] )` |
| `MEDIAN` | `MEDIAN` | Statistical | §18.17.7.209 p.2296 | 1–255 | `MEDIAN ( argument-list )` |
| `MID` | `MID` | Text and Data | §18.17.7.210 p.2296 | 3 | `MID ( string , start-pos , number-chars )` |
| `MIDB` | `MIDB` | Text and Data | §18.17.7.211 p.2297 | 3 | `MIDB ( string , start-pos , number-bytes )` |
| `MIN` | `MIN` | Statistical | §18.17.7.212 p.2298 | 1–255 | `MIN ( argument-list )` |
| `MINA` | `MINA` | Statistical | §18.17.7.213 p.2299 | 1–255 | `MINA ( argument-list )` |
| `MINIFS` | `_xlfn.MINIFS` |  | MS-XLSX §2.2.3 p.69 | 3–253 |  |
| `MINUTE` | `MINUTE` | Date and Time | §18.17.7.214 p.2300 | 1 | `MINUTE ( time-value )` |
| `MINVERSE` | `MINVERSE` | Math and Trig | §18.17.7.215 p.2301 | 1 | `MINVERSE ( array )` |
| `MIRR` | `MIRR` | Financial | §18.17.7.216 p.2301 | 3 | `MIRR ( values , finance-rate , reinvest-rate )` |
| `MMULT` | `MMULT` | Math and Trig | §18.17.7.217 p.2302 | 2 | `MMULT ( array-1 , array-2 )` |
| `MOD` | `MOD` | Math and Trig | §18.17.7.218 p.2303 | 2 | `MOD ( x , y )` |
| `MODE` | `MODE` | Statistical | §18.17.7.219 p.2304 | 1–255 | `MODE ( argument-list )` |
| `MODE.MULT` | `_xlfn.MODE.MULT` |  | MS-XLSX §2.2.3 p.69 | 1–254 |  |
| `MODE.SNGL` | `_xlfn.MODE.SNGL` |  | MS-XLSX §2.2.3 p.69 | 1–254 |  |
| `MONTH` | `MONTH` | Date and Time | §18.17.7.220 p.2305 | 1 | `MONTH ( date-value )` |
| `MROUND` | `MROUND` | Math and Trig | §18.17.7.221 p.2305 | 2 | `MROUND ( x , multiple )` |
| `MULTINOMIAL` | `MULTINOMIAL` | Math and Trig | §18.17.7.222 p.2306 | 1–255 | `MULTINOMIAL ( argument-list )` |
| `MUNIT` | `_xlfn.MUNIT` |  | MS-XLSX §2.2.3 p.69 | 1 |  |
| `N` | `N` | Information | §18.17.7.223 p.2307 | 1 | `N ( value )` |
| `NA` | `NA` | Information | §18.17.7.224 p.2308 | 0 | `NA ( )` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST` |  | MS-XLSX §2.2.3 p.69 | 4 |  |
| `NEGBINOMDIST` | `NEGBINOMDIST` | Statistical | §18.17.7.225 p.2308 | 3 | `NEGBINOMDIST ( number-failures , number-successes , success-probability )` |
| `NETWORKDAYS` | `NETWORKDAYS` | Date and Time | §18.17.7.226 p.2309 | 2–3 | `NETWORKDAYS ( start-date , end-date [ , holidays ] )` |
| `NETWORKDAYS.INTL` | `NETWORKDAYS.INTL` | Date and Time | §18.17.7.227 p.2310 | 2–4 | `Number form: NETWORKDAYS.INTL ( start-date , end-date [ , [ weekend-number ][ , holidays ]] )`<br>`String form: NETWORKDAYS.INTL ( start-date , end-date [ , [ weekend-string ][ , holidays ]] )` |
| `NOMINAL` | `NOMINAL` | Financial | §18.17.7.228 p.2312 | 2 | `NOMINAL ( effect-rate , npery )` |
| `NORM.DIST` | `_xlfn.NORM.DIST` |  | MS-XLSX §2.2.3 p.69 | 4 |  |
| `NORM.INV` | `_xlfn.NORM.INV` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `NORM.S.INV` | `_xlfn.NORM.S.INV` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `NORMDIST` | `NORMDIST` | Statistical | §18.17.7.229 p.2312 | 4 | `NORMDIST ( x , mean , standard-deviation , cumulative-flag )` |
| `NORMINV` | `NORMINV` | Statistical | §18.17.7.230 p.2313 | 3 | `NORMINV ( probability , mean , standard-deviation )` |
| `NORMSDIST` | `NORMSDIST` | Statistical | §18.17.7.231 p.2314 | 1 | `NORMSDIST ( z )` |
| `NORMSINV` | `NORMSINV` | Statistical | §18.17.7.232 p.2315 | 1 | `NORMSINV ( probability )` |
| `NOT` | `NOT` | Logical | §18.17.7.233 p.2315 | 1 | `NOT ( logical-value )` |
| `NOW` | `NOW` | Date and Time | §18.17.7.234 p.2316 | 0 | `NOW ( )` |
| `NPER` | `NPER` | Financial | §18.17.7.235 p.2316 | 3–5 | `NPER ( rate , pmt , pv [ , [ fv ] [ , [ type ] ] ] )` |
| `NPV` | `NPV` | Financial | §18.17.7.236 p.2317 | 2–255 | `NPV ( rate , argument-list )` |
| `NUMBERSTRING` | `NUMBERSTRING` |  | MS-XLSX §2.2.2 p.51 | 2 |  |
| `NUMBERVALUE` | `_xlfn.NUMBERVALUE` |  | MS-XLSX §2.2.3 p.70 | 1–3 |  |
| `OCT2BIN` | `OCT2BIN` | Engineering | §18.17.7.237 p.2318 | 1–2 | `OCT2BIN ( number [ , num-bin-digits ] )` |
| `OCT2DEC` | `OCT2DEC` | Engineering | §18.17.7.238 p.2319 | 1 | `OCT2DEC ( number )` |
| `OCT2HEX` | `OCT2HEX` | Engineering | §18.17.7.239 p.2320 | 1–2 | `OCT2HEX ( number [ , num-hex-digits ] )` |
| `ODD` | `ODD` | Math and Trig | §18.17.7.240 p.2321 | 1 | `ODD ( x )` |
| `ODDFPRICE` | `ODDFPRICE` | Financial | §18.17.7.241 p.2322 | 8–9 | `ODDFPRICE ( settlement , maturity , issue , first-coupon , rate , yld , redemption , frequency [ , [ basis ] ] )` |
| `ODDFYIELD` | `ODDFYIELD` | Financial | §18.17.7.242 p.2326 | 8–9 | `ODDFYIELD ( settlement , maturity , issue , first-coupon , rate , pr , redemption , frequency [ , [ basis ] ] )` |
| `ODDLPRICE` | `ODDLPRICE` | Financial | §18.17.7.243 p.2329 | 7–8 | `ODDLPRICE ( settlement , maturity , last-interest , rate , yld , redemption , frequency [ , [ basis ] ] )` |
| `ODDLYIELD` | `ODDLYIELD` | Financial | §18.17.7.244 p.2332 | 7–8 | `ODDLYIELD ( settlement , maturity , last-interest , rate , pr , redemption , frequency [ , [ basis ] ] )` |
| `OFFSET` | `OFFSET` | Lookup and Reference | §18.17.7.245 p.2335 | 3–5 | `OFFSET ( reference , rows , cols [ , [ height ] [ , [ width ] ] ] )` |
| `OR` | `OR` | Logical | §18.17.7.246 p.2336 | 1–255 | `OR ( argument-list )` |
| `PDURATION` | `_xlfn.PDURATION` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `PEARSON` | `PEARSON` | Statistical | §18.17.7.247 p.2337 | 2 | `PEARSON ( array-1 , array-2 )` |
| `PERCENTILE` | `PERCENTILE` | Statistical | §18.17.7.248 p.2338 | 2 | `PERCENTILE ( array , k ) th` |
| `PERCENTILE.EXC` | `_xlfn.PERCENTILE.EXC` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `PERCENTILE.INC` | `_xlfn.PERCENTILE.INC` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `PERCENTRANK` | `PERCENTRANK` | Statistical | §18.17.7.249 p.2338 | 2–3 | `PERCENTRANK ( array , x [ , significance ] )` |
| `PERCENTRANK.EXC` | `_xlfn.PERCENTRANK.EXC` |  | MS-XLSX §2.2.3 p.70 | 2–3 |  |
| `PERCENTRANK.INC` | `_xlfn.PERCENTRANK.INC` |  | MS-XLSX §2.2.3 p.70 | 2–3 |  |
| `PERMUT` | `PERMUT` | Statistical | §18.17.7.250 p.2339 | 2 | `PERMUT ( number , number-chosen )` |
| `PERMUTATIONA` | `_xlfn.PERMUTATIONA` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `PHI` | `_xlfn.PHI` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `PHONETIC` | `PHONETIC` | Text and Data | §18.17.7.251 p.2340 | 1 | `PHONETIC ( string )` |
| `PI` | `PI` | Math and Trig | §18.17.7.252 p.2340 | 0 | `PI ( )` |
| `PMT` | `PMT` | Financial | §18.17.7.253 p.2341 | 3–5 | `PMT ( rate , nper , pv [ , [ fv ] [ , [ type ] ] ] )` |
| `POISSON` | `POISSON` | Statistical | §18.17.7.254 p.2342 | 3 | `POISSON ( x , mean , cumulative-flag )` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `POWER` | `POWER` | Math and Trig | §18.17.7.255 p.2343 | 2 | `POWER ( x , y )` |
| `PPMT` | `PPMT` | Financial | §18.17.7.256 p.2344 | 4–6 | `PPMT ( rate , per , nper , pv [ , [ fv ] [ , [ type ] ] ] )` |
| `PQSOURCE` | `_xlfn.PQSOURCE` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `PRICE` | `PRICE` | Financial | §18.17.7.257 p.2345 | 6–7 | `PRICE ( settlement , maturity , rate , yld , redemption , frequency [ , [ basis ] ] )` |
| `PRICEDISC` | `PRICEDISC` | Financial | §18.17.7.258 p.2348 | 4–5 | `PRICEDISC ( settlement , maturity , discount , redemption [ , [ basis ] ] )` |
| `PRICEMAT` | `PRICEMAT` | Financial | §18.17.7.259 p.2351 | 5–6 | `PRICEMAT ( settlement , maturity , issue , rate , yld [ , [ basis ] ] )` |
| `PROB` | `PROB` | Statistical | §18.17.7.260 p.2353 | 3–4 | `PROB ( x-range , probability-range , lower-limit [ , upper-limit ] )` |
| `PRODUCT` | `PRODUCT` | Math and Trig | §18.17.7.261 p.2354 | 1–255 | `PRODUCT ( argument-list )` |
| `PROPER` | `PROPER` | Text and Data | §18.17.7.262 p.2355 | 1 | `PROPER ( string )` |
| `PV` | `PV` | Financial | §18.17.7.263 p.2356 | 3–5 | `PV ( rate , nper , pmt [ , [ fv ] [ , [ type ] ] ] )` |
| `PY` | `_xlfn._xlws.PY` |  | MS-XLSX §2.2.3 p.67 | 2–254 |  |
| `PYTHON_STR` | `_xlfn.PYTHON_STR` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `PYTHON_TYPE` | `_xlfn.PYTHON_TYPE` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `PYTHON_TYPENAME` | `_xlfn.PYTHON_TYPENAME` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `QUARTILE` | `QUARTILE` | Statistical | §18.17.7.264 p.2357 | 2 | `QUARTILE ( array , result-category )` |
| `QUARTILE.EXC` | `_xlfn.QUARTILE.EXC` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `QUARTILE.INC` | `_xlfn.QUARTILE.INC` |  | MS-XLSX §2.2.3 p.70 | 2 |  |
| `QUERYSTRING` | `_xlfn.QUERYSTRING` |  | MS-XLSX §2.2.3 p.70 | 2–254 |  |
| `QUOTIENT` | `QUOTIENT` | Math and Trig | §18.17.7.265 p.2358 | 2 | `QUOTIENT ( dividend , divisor )` |
| `RADIANS` | `RADIANS` | Math and Trig | §18.17.7.266 p.2358 | 1 | `RADIANS ( angle )` |
| `RAND` | `RAND` | Math and Trig | §18.17.7.267 p.2359 | 0 | `RAND ( )` |
| `RANDARRAY` | `_xlfn.RANDARRAY` |  | MS-XLSX §2.2.3 p.70 | 0–5 |  |
| `RANDBETWEEN` | `RANDBETWEEN` | Math and Trig | §18.17.7.268 p.2359 | 2 | `RANDBETWEEN ( lower-bound , upper-bound )` |
| `RANK` | `RANK` | Statistical | §18.17.7.269 p.2360 | 2–3 | `RANK ( number , number-list [ , order ] )` |
| `RANK.AVG` | `_xlfn.RANK.AVG` |  | MS-XLSX §2.2.3 p.70 | 2–3 |  |
| `RANK.EQ` | `_xlfn.RANK.EQ` |  | MS-XLSX §2.2.3 p.70 | 2–3 |  |
| `RATE` | `RATE` | Financial | §18.17.7.270 p.2361 | 3–6 | `RATE ( nper , pmt , pv [ , [ [ fv ] [ , [ [ type ] [ , [ guess ] ] ] ] ] ] )` |
| `RECEIVED` | `RECEIVED` | Financial | §18.17.7.271 p.2362 | 4–5 | `RECEIVED ( settlement , maturity , investment , discount [ , [ basis ] ] )` |
| `REDUCE` | `_xlfn.REDUCE` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `REPLACE` | `REPLACE` | Text and Data | §18.17.7.272 p.2364 | 4 | `REPLACE ( string-1 , start-pos , number-chars , string-2 )` |
| `REPLACEB` | `REPLACEB` | Text and Data | §18.17.7.273 p.2365 | 4 | `REPLACEB ( string-1 , start-pos , number-bytes , string-2 )` |
| `REPT` | `REPT` | Text and Data | §18.17.7.274 p.2366 | 2 | `REPT ( string , replication-count )` |
| `RIGHT` | `RIGHT` | Text and Data | §18.17.7.275 p.2367 | 1–2 | `RIGHT ( string [ , number-chars ] )` |
| `RIGHTB` | `RIGHTB` | Text and Data | §18.17.7.276 p.2368 | 1–2 (2) | `RIGHTB ( string , [ number-bytes ] )` |
| `ROMAN` | `ROMAN` | Math and Trig | §18.17.7.277 p.2368 | 1–2 (2) | `ROMAN ( number , form )` |
| `ROUND` | `ROUND` | Math and Trig | §18.17.7.278 p.2370 | 2 | `ROUND ( x , number-digits )` |
| `ROUNDBAHTDOWN` | `ROUNDBAHTDOWN` |  | MS-XLSX §2.2.2 p.52 | 1 |  |
| `ROUNDBAHTUP` | `ROUNDBAHTUP` |  | MS-XLSX §2.2.2 p.52 | 1 |  |
| `ROUNDDOWN` | `ROUNDDOWN` | Math and Trig | §18.17.7.279 p.2370 | 2 | `ROUNDDOWN ( x , number-digits )` |
| `ROUNDUP` | `ROUNDUP` | Math and Trig | §18.17.7.280 p.2371 | 2 | `ROUNDUP ( x , number-digits )` |
| `ROW` | `ROW` | Lookup and Reference | §18.17.7.281 p.2372 | 0–1 | `ROW ( [ reference ] )` |
| `ROWS` | `ROWS` | Lookup and Reference | §18.17.7.282 p.2373 | 1 | `ROWS ( array )` |
| `RRI` | `_xlfn.RRI` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `RSQ` | `RSQ` | Statistical | §18.17.7.283 p.2373 | 2 | `RSQ ( known-ys , known-xs )` |
| `RTD` | `RTD` | Lookup and Reference | §18.17.7.284 p.2374 | 3–255 | `RTD ( progID , [ rtd-server ] , argument-list )` |
| `SCAN` | `_xlfn.SCAN` |  | MS-XLSX §2.2.3 p.70 | 3 |  |
| `SEARCH` | `SEARCH` | Text and Data | §18.17.7.285 p.2375 | 2–3 | `SEARCH ( string-1 , string-2 [ , start-pos ] )` |
| `SEARCHB` | `SEARCHB` | Text and Data | §18.17.7.286 p.2376 | 2–3 | `SEARCHB ( string-1 , string-2 [ , start-pos ] )` |
| `SEC` | `_xlfn.SEC` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `SECH` | `_xlfn.SECH` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `SECOND` | `SECOND` | Date and Time | §18.17.7.287 p.2377 | 1 | `SECOND ( time-value )` |
| `SEQUENCE` | `_xlfn.SEQUENCE` |  | MS-XLSX §2.2.3 p.70 | 1–4 |  |
| `SERIES` | `SERIES` |  | MS-XLSX §2.2.2 p.52 | 4–5 |  |
| `SERIESSUM` | `SERIESSUM` | Math and Trig | §18.17.7.288 p.2378 | 4 | `SERIESSUM ( input-value , initial-power , step , coefficients )` |
| `SHEET` | `_xlfn.SHEET` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `SHEETS` | `_xlfn.SHEETS` |  | MS-XLSX §2.2.3 p.70 | 1 |  |
| `SIGN` | `SIGN` | Math and Trig | §18.17.7.289 p.2379 | 1 | `SIGN ( x )` |
| `SIN` | `SIN` | Math and Trig | §18.17.7.290 p.2379 | 1 | `SIN ( x )` |
| `SINH` | `SINH` | Math and Trig | §18.17.7.291 p.2380 | 1 | `SINH ( x )` |
| `SKEW` | `SKEW` | Statistical | §18.17.7.292 p.2380 | 1–255 | `SKEW ( argument-list )` |
| `SKEW.P` | `_xlfn.SKEW.P` |  | MS-XLSX §2.2.3 p.70 | 1–254 |  |
| `SLN` | `SLN` | Financial | §18.17.7.293 p.2381 | 3 | `SLN ( cost , salvage , life )` |
| `SLOPE` | `SLOPE` | Statistical | §18.17.7.294 p.2382 | 2 | `SLOPE ( known-ys , known-xs )` |
| `SMALL` | `SMALL` | Statistical | §18.17.7.295 p.2383 | 2 | `SMALL ( array , k ) th` |
| `SORT` | `_xlfn._xlws.SORT` |  | MS-XLSX §2.2.3 p.67 | 1–4 |  |
| `SORTBY` | `_xlfn.SORTBY` |  | MS-XLSX §2.2.3 p.70 | 2–253 |  |
| `SQRT` | `SQRT` | Math and Trig | §18.17.7.296 p.2384 | 1 | `SQRT ( x )` |
| `SQRTPI` | `SQRTPI` | Math and Trig | §18.17.7.297 p.2384 | 1 | `SQRTPI ( x )` |
| `STANDARDIZE` | `STANDARDIZE` | Statistical | §18.17.7.298 p.2385 | 3 | `STANDARDIZE ( x , mean , standard-dev )` |
| `STDEV` | `STDEV` | Statistical | §18.17.7.299 p.2386 | 1–255 | `STDEV ( argument-list )` |
| `STDEV.P` | `_xlfn.STDEV.P` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `STDEV.S` | `_xlfn.STDEV.S` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `STDEVA` | `STDEVA` | Statistical | §18.17.7.300 p.2387 | 1–255 | `STDEVA ( argument-list )` |
| `STDEVP` | `STDEVP` | Statistical | §18.17.7.301 p.2388 | 1–255 | `STDEVP ( argument-list )` |
| `STDEVPA` | `STDEVPA` | Statistical | §18.17.7.302 p.2389 | 1–255 | `STDEVPA ( argument-list )` |
| `STEYX` | `STEYX` | Statistical | §18.17.7.303 p.2390 | 2 | `STEYX ( known-ys , known-xs )` |
| `SUBSTITUTE` | `SUBSTITUTE` | Text and Data | §18.17.7.304 p.2391 | 3–4 | `SUBSTITUTE ( string , old-string , new-string [ , occurrence ] )` |
| `SUBTOTAL` | `SUBTOTAL` | Math and Trig | §18.17.7.305 p.2392 | 2–255 | `SUBTOTAL ( function-number , argument-list )` |
| `SUM` | `SUM` | Math and Trig | §18.17.7.306 p.2393 | 1–255 | `SUM ( argument-list )` |
| `SUMIF` | `SUMIF` | Math and Trig | §18.17.7.307 p.2394 | 2–3 | `SUMIF ( cell-range , selection-criteria [ , sum-range ] )` |
| `SUMIFS` | `SUMIFS` | Math and Trig | §18.17.7.308 p.2395 | 3–255 | `SUMIFS ( sum-range , cell-range-1 , selection-criteria-1 [ , cell-range-2 , selection-criteria-2 [ , … ] ] )` |
| `SUMPRODUCT` | `SUMPRODUCT` | Math and Trig | §18.17.7.309 p.2396 | 1–255 | `SUMPRODUCT ( argument-list )` |
| `SUMSQ` | `SUMSQ` | Math and Trig | §18.17.7.310 p.2397 | 1–255 | `SUMSQ ( argument-list )` |
| `SUMX2MY2` | `SUMX2MY2` | Math and Trig | §18.17.7.311 p.2397 | 2 | `SUMX2MY2 ( array-1 , array-2 )` |
| `SUMX2PY2` | `SUMX2PY2` | Math and Trig | §18.17.7.312 p.2398 | 2 | `SUMX2PY2 ( array-1 , array-2 )` |
| `SUMXMY2` | `SUMXMY2` | Math and Trig | §18.17.7.313 p.2399 | 2 | `SUMXMY2 ( array-1 , array-2 )` |
| `SWITCH` | `_xlfn.SWITCH` |  | MS-XLSX §2.2.3 p.71 | 4–254 |  |
| `SYD` | `SYD` | Financial | §18.17.7.314 p.2400 | 4 | `SYD ( cost , salvage , life , per )` |
| `T` | `T` | Text and Data | §18.17.7.315 p.2401 | 1 | `T ( value )` |
| `T.DIST` | `_xlfn.T.DIST` |  | MS-XLSX §2.2.3 p.71 | 3 |  |
| `T.DIST.2T` | `_xlfn.T.DIST.2T` |  | MS-XLSX §2.2.3 p.71 | 2 |  |
| `T.DIST.RT` | `_xlfn.T.DIST.RT` |  | MS-XLSX §2.2.3 p.71 | 2 |  |
| `T.INV` | `_xlfn.T.INV` |  | MS-XLSX §2.2.3 p.71 | 2 |  |
| `T.INV.2T` | `_xlfn.T.INV.2T` |  | MS-XLSX §2.2.3 p.71 | 2 |  |
| `T.TEST` | `_xlfn.T.TEST` |  | MS-XLSX §2.2.3 p.71 | 4 |  |
| `TAKE` | `_xlfn.TAKE` |  | MS-XLSX §2.2.3 p.71 | 2–3 |  |
| `TAN` | `TAN` | Math and Trig | §18.17.7.316 p.2401 | 1 | `TAN ( x )` |
| `TANH` | `TANH` | Math and Trig | §18.17.7.317 p.2402 | 1 | `TANH ( x )` |
| `TBILLEQ` | `TBILLEQ` | Financial | §18.17.7.318 p.2402 | 3 | `TBILLEQ ( settlement , maturity , discount )` |
| `TBILLPRICE` | `TBILLPRICE` | Financial | §18.17.7.319 p.2403 | 3 | `TBILLPRICE ( settlement , maturity , discount )` |
| `TBILLYIELD` | `TBILLYIELD` | Financial | §18.17.7.320 p.2404 | 3 | `TBILLYIELD ( settlement , maturity , pr )` |
| `TDIST` | `TDIST` | Statistical | §18.17.7.321 p.2405 | 3 | `TDIST ( x , degrees-freedom , distribution-tails )` |
| `TEXT` | `TEXT` | Text and Data | §18.17.7.322 p.2406 | 2 | `TEXT ( value , format )` |
| `TEXTAFTER` | `_xlfn.TEXTAFTER` |  | MS-XLSX §2.2.3 p.71 | 2–6 |  |
| `TEXTBEFORE` | `_xlfn.TEXTBEFORE` |  | MS-XLSX §2.2.3 p.71 | 2–6 |  |
| `TEXTJOIN` | `_xlfn.TEXTJOIN` |  | MS-XLSX §2.2.3 p.71 | 3–254 |  |
| `TEXTSPLIT` | `_xlfn.TEXTSPLIT` |  | MS-XLSX §2.2.3 p.71 | 2–6 |  |
| `THAIDAYOFWEEK` | `THAIDAYOFWEEK` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAIDIGIT` | `THAIDIGIT` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAIMONTHOFYEAR` | `THAIMONTHOFYEAR` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAINUMSOUND` | `THAINUMSOUND` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAINUMSTRING` | `THAINUMSTRING` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAISTRINGLENGTH` | `THAISTRINGLENGTH` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `THAIYEAR` | `THAIYEAR` |  | MS-XLSX §2.2.2 p.53 | 1 |  |
| `TIME` | `TIME` | Date and Time | §18.17.7.323 p.2406 | 3 | `TIME ( hour , minute , second )` |
| `TIMEVALUE` | `TIMEVALUE` | Date and Time | §18.17.7.324 p.2407 | 1 | `TIMEVALUE ( date-time-string )` |
| `TINV` | `TINV` | Statistical | §18.17.7.325 p.2408 | 2 | `TINV ( probability , degrees-freedom )` |
| `TOCOL` | `_xlfn.TOCOL` |  | MS-XLSX §2.2.3 p.71 | 1–3 |  |
| `TODAY` | `TODAY` | Date and Time | §18.17.7.326 p.2408 | 0 | `TODAY ( )` |
| `TOROW` | `_xlfn.TOROW` |  | MS-XLSX §2.2.3 p.71 | 1–3 |  |
| `TRANSPOSE` | `TRANSPOSE` | Lookup and Reference | §18.17.7.327 p.2409 | 1 | `TRANSPOSE ( array )` |
| `TREND` | `TREND` | Statistical | §18.17.7.328 p.2409 | 1–4 | `TREND ( known-ys [ , [ known-xs ] [ , [ new-xs ] [ , const-flag ] ] )` |
| `TRIM` | `TRIM` | Text and Data | §18.17.7.329 p.2410 | 1 | `TRIM ( string )` |
| `TRIMMEAN` | `TRIMMEAN` | Statistical | §18.17.7.330 p.2411 | 2 | `TRIMMEAN ( array , percent )` |
| `TRUE` | `TRUE` | Logical | §18.17.7.331 p.2411 | 0 | `TRUE ( )` |
| `TRUNC` | `TRUNC` | Math and Trig | §18.17.7.332 p.2412 | 1–2 | `TRUNC ( x [ , number-digits ] )` |
| `TTEST` | `TTEST` | Statistical | §18.17.7.333 p.2412 | 4 | `TTEST ( array-1 , array-2 , distribution-tails , test-type )` |
| `TYPE` | `TYPE` | Information | §18.17.7.334 p.2414 | 1 | `TYPE ( value )` |
| `UNICHAR` | `_xlfn.UNICHAR` |  | MS-XLSX §2.2.3 p.71 | 1 |  |
| `UNICODE` | `_xlfn.UNICODE` |  | MS-XLSX §2.2.3 p.71 | 1 |  |
| `UNIQUE` | `_xlfn.UNIQUE` |  | MS-XLSX §2.2.3 p.71 | 1–3 |  |
| `UPPER` | `UPPER` | Text and Data | §18.17.7.335 p.2415 | 1 | `UPPER ( string )` |
| `USDOLLAR` | `USDOLLAR` |  | §18.17.7.336 p.2415 | 1–2 | `USDOLLAR ( number [ , num-decimal ] )` |
| `VALUE` | `VALUE` | Text and Data | §18.17.7.337 p.2416 | 1 | `VALUE ( string )` |
| `VAR` | `VAR` | Statistical | §18.17.7.338 p.2416 | 1–255 | `VAR ( argument-list )` |
| `VAR.P` | `_xlfn.VAR.P` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `VAR.S` | `_xlfn.VAR.S` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `VARA` | `VARA` | Statistical | §18.17.7.339 p.2417 | 1–255 | `VARA ( argument-list )` |
| `VARP` | `VARP` | Statistical | §18.17.7.340 p.2418 | 1–255 | `VARP ( argument-list )` |
| `VARPA` | `VARPA` | Statistical | §18.17.7.341 p.2419 | 1–255 | `VARPA ( argument-list )` |
| `VDB` | `VDB` | Financial | §18.17.7.342 p.2420 | 5–7 | `VDB ( cost , salvage , life , start-period , end-period [ , [ [ factor ] [ , [ no-switch-flag ] ] ] ] ] )` |
| `VLOOKUP` | `VLOOKUP` | Lookup and Reference | §18.17.7.343 p.2421 | 3–4 | `VLOOKUP ( lookup-value , table-array , col-index-num [ , [ range-lookup-flag ] ] )` |
| `VSTACK` | `_xlfn.VSTACK` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `WEBSERVICE` | `_xlfn.WEBSERVICE` |  | MS-XLSX §2.2.3 p.71 | 1–2 |  |
| `WEEKDAY` | `WEEKDAY` | Date and Time | §18.17.7.344 p.2423 | 1–2 | `WEEKDAY ( serial-value [ , weekday-start-flag ] )` |
| `WEEKNUM` | `WEEKNUM` | Date and Time | §18.17.7.345 p.2424 | 1–2 | `WEEKNUM ( serial-value [ , weekday-start-flag ] )` |
| `WEIBULL` | `WEIBULL` | Statistical | §18.17.7.346 p.2426 | 4 | `WEIBULL ( x , alpha , beta , cumulative-flag )` |
| `WEIBULL.DIST` | `_xlfn.WEIBULL.DIST` |  | MS-XLSX §2.2.3 p.71 | 4 |  |
| `WORKDAY` | `WORKDAY` | Date and Time | §18.17.7.347 p.2427 | 2–3 | `WORKDAY ( start-date , day-offset [ , holidays ] )` |
| `WORKDAY.INTL` | `WORKDAY.INTL` | Date and Time | §18.17.7.348 p.2428 | 2–4 | `Number form: WORKDAY.INTL ( start-date , day-offset [ ,[ weekend-number ] [ , holidays ]] )`<br>`String form: WORKDAY.INTL ( start-date , day-offset [ , [ weekend-string ] [ , holidays ]] )` |
| `WRAPCOLS` | `_xlfn.WRAPCOLS` |  | MS-XLSX §2.2.3 p.71 | 2–3 |  |
| `WRAPROWS` | `_xlfn.WRAPROWS` |  | MS-XLSX §2.2.3 p.71 | 2–3 |  |
| `XIRR` | `XIRR` | Financial | §18.17.7.349 p.2430 | 2–3 | `XIRR ( values , dates [ , [ guess ] ] )` |
| `XLOOKUP` | `_xlfn.XLOOKUP` |  | MS-XLSX §2.2.3 p.71 | 3–6 |  |
| `XNPV` | `XNPV` | Financial | §18.17.7.350 p.2431 | 3 | `XNPV ( rate , values , dates )` |
| `XOR` | `_xlfn.XOR` |  | MS-XLSX §2.2.3 p.71 | 1–254 |  |
| `YEAR` | `YEAR` | Date and Time | §18.17.7.351 p.2432 | 1 | `YEAR ( date-value )` |
| `YEARFRAC` | `YEARFRAC` | Date and Time | §18.17.7.352 p.2433 | 2–3 | `YEARFRAC ( start-date , end-date [ , basis ] )` |
| `YIELD` | `YIELD` | Financial | §18.17.7.353 p.2436 | 6–7 | `YIELD ( settlement , maturity , rate , pr , redemption , frequency [ , [ basis ] ] )` |
| `YIELDDISC` | `YIELDDISC` | Financial | §18.17.7.354 p.2439 | 4–5 | `YIELDDISC ( settlement , maturity , pr , redemption [ , [ basis ] ] )` |
| `YIELDMAT` | `YIELDMAT` | Financial | §18.17.7.355 p.2442 | 5–6 | `YIELDMAT ( settlement , maturity , issue , rate , pr [ , [ basis ] ] )` |
| `Z.TEST` | `_xlfn.Z.TEST` |  | MS-XLSX §2.2.3 p.71 | 2–3 |  |
| `ZTEST` | `ZTEST` | Statistical | §18.17.7.356 p.2444 | 2–3 | `ZTEST ( array , test-value [ , sigma ] )` |

## Macro sheet functions (109)

Function calls the grammar allows on Excel 4 macro sheets only. The grammar of [MS-XLSX] names them and counts their arguments; it does not describe them.

`ABSREF` 2, `ACTIVE.CELL` 0, `ADD.BAR` 1, `ADD.COMMAND` 3–5, `ADD.MENU` 2–4, `ADD.TOOLBAR` 1–2, `APP.TITLE` 1, `ARGUMENT` 1–3, `BREAK` 0, `CALL` 1–255, `CALLER` 0, `CANCEL.KEY` 1–2, `CHECK.COMMAND` 4–5, `CREATE.OBJECT` 2–11, `CUSTOM.REPEAT` 1–3, `CUSTOM.UNDO` 1–2, `DELETE.BAR` 1, `DELETE.COMMAND` 3–4, `DELETE.MENU` 2–3, `DELETE.TOOLBAR` 1, `DEREF` 1, `DIALOG.BOX` 1, `DIRECTORY` 1, `DOCUMENTS` 1–2, `ECHO` 1, `ELSE` 0, `ELSE.IF` 1, `ENABLE.COMMAND` 4–5, `ENABLE.TOOL` 3, `END.IF` 0, `ERROR` 1–2, `EVALUATE` 1, `EXEC` 1–4, `EXECUTE` 2, `FCLOSE` 1, `FILES` 1–2, `FOPEN` 1–2, `FOR` 3–4, `FOR.CELL` 1–3, `FORMULA.CONVERT` 2–5, `FPOS` 1–2, `FREAD` 2, `FREADLN` 1, `FSIZE` 1, `FWRITE` 2, `FWRITELN` 2, `GET.BAR` 1–4, `GET.CELL` 1–2, `GET.CHART.ITEM` 1–3, `GET.DEF` 1–3, `GET.DOCUMENT` 1–2, `GET.FORMULA` 1, `GET.LINK.INFO` 2–4, `GET.MOVIE` 2–3, `GET.NAME` 1–2, `GET.NOTE` 1–3, `GET.OBJECT` 1–5, `GET.TOOL` 1–3, `GET.TOOLBAR` 1–2, `GET.WINDOW` 1–2, `GET.WORKBOOK` 1–2, `GET.WORKSPACE` 1, `GOTO` 1, `GROUP` 0, `HALT` 1, `HELP` 1, `IF` 1–3, `INITIATE` 2, `INPUT` 1–7, `LAST.ERROR` 0, `LINKS` 1–2, `MOVIE.COMMAND` 3–4, `NAMES` 1–3, `NEXT` 0, `NOTE` 1–4, `OPEN.DIALOG` 1–4, `OPTIONS.LISTS.GET` 1, `PAUSE` 1, `POKE` 3, `PRESS.TOOL` 3, `REFTEXT` 2, `REGISTER` 1–255, `REGISTER.ID` 2–3, `RELREF` 2, `RENAME.COMMAND` 4–5, `REQUEST` 2, `RESET.TOOLBAR` 1, `RESTART` 1, `RESULT` 1, `RESUME` 1, `RETURN` 1, `SAVE.DIALOG` 1–5, `SAVE.TOOLBAR` 1–2, `SCENARIO.GET` 1–2, `SELECTION` 0, `SET.NAME` 1–2, `SET.VALUE` 2, `SHOW.BAR` 1, `SPELLING.CHECK` 1–3, `STEP` 0, `TERMINATE` 1, `TEXT.BOX` 1–4, `TEXTREF` 1–2, `UNREGISTER` 1, `VIEW.GET` 1–2, `VOLATILE` 1, `WHILE` 1, `WINDOW.TITLE` 1, `WINDOWS` 1–2

## Macro sheet commands (395)

Commands of Excel 4 macro sheets; `?` marks those with a dialog form (`NAME?(…)`). The grammar of [MS-XLSX] names them and counts their arguments; it does not describe them.

`A1.R1C1` 1, `ACTIVATE?` 1–2, `ACTIVATE.NEXT` 1, `ACTIVATE.NOTES` 1–2, `ACTIVATE.PREV` 1, `ACTIVE.CELL.FONT?` 1–14, `ADD.ARROW` 0, `ADD.CHART.AUTOFORMAT?` 1–2, `ADD.LIST.ITEM` 1–2, `ADD.OVERLAY` 0, `ADD.PRINT.AREA` 0, `ADD.TOOL` 1–3, `ADDIN.MANAGER?` 1–3, `ALERT` 1–3, `ALIGNMENT?` 1–10, `APP.ACTIVATE` 1–2, `APP.ACTIVATE.MICROSOFT` 1, `APP.MAXIMIZE` 0, `APP.MINIMIZE` 0, `APP.MOVE?` 1–2, `APP.RESTORE` 0, `APP.SIZE?` 1–2, `APPLY.NAMES?` 1–7, `APPLY.STYLE?` 1, `ARRANGE.ALL?` 1–4, `ASSIGN.TO.OBJECT?` 1, `ASSIGN.TO.TOOL?` 1–3, `ATTACH.TEXT?` 1–3, `ATTACH.TOOLBARS?` 0, `ATTRIBUTES?` 1–2, `AUTO.OUTLINE` 0, `AUTOCORRECT?` 1–2, `AXES?` 1–6, `BEEP` 1, `BORDER?` 1–27, `BRING.TO.FRONT` 0, `CALCULATE.DOCUMENT` 0, `CALCULATE.NOW` 0, `CALCULATION?` 1–11, `CANCEL.COPY` 1, `CELL.PROTECTION?` 1–2, `CHANGE.LINK?` 1–3, `CHART.ADD.DATA?` 1–6, `CHART.TREND?` 1–8, `CHART.WIZARD?` 1–14, `CHECKBOX.PROPERTIES?` 1–5, `CLEAR?` 1, `CLEAR.OUTLINE` 0, `CLEAR.PRINT.AREA` 0, `CLEAR.ROUTING.SLIP` 1, `CLOSE` 1–2, `CLOSE.ALL` 0, `COLOR.PALETTE?` 1, `COLUMN.WIDTH?` 1–5, `COMBINATION?` 1, `CONSOLIDATE?` 1–5, `CONSTRAIN.NUMERIC` 1, `COPY` 1–2, `COPY.CHART?` 1, `COPY.PICTURE?` 1–3, `COPY.TOOL` 1–2, `CREATE.NAMES?` 1–4, `CREATE.PUBLISHER?` 1–4, `CUSTOMIZE.TOOLBAR?` 1, `CUT` 1–2, `DATA.DELETE?` 0, `DATA.FIND` 1, `DATA.FIND.NEXT` 0, `DATA.FIND.PREV` 0, `DATA.FORM` 0, `DATA.LABEL?` 1–10, `DATA.SERIES?` 1–6, `DEFINE.NAME?` 1–7, `DEFINE.STYLE?` 1–14, `DELETE.ARROW` 0, `DELETE.CHART.AUTOFORMAT` 1, `DELETE.FORMAT?` 1, `DELETE.NAME?` 1, `DELETE.NOTE` 1, `DELETE.OVERLAY` 0, `DELETE.STYLE` 1, `DELETE.TOOL` 1–2, `DEMOTE?` 1, `DISABLE.INPUT` 1, `DISPLAY?` 1–9, `DUPLICATE` 0, `EDIT.COLOR?` 1–4, `EDIT.DELETE?` 1, `EDIT.OBJECT` 1, `EDIT.REPEAT` 0, `EDIT.SERIES?` 1–7, `EDIT.TOOL` 1–2, `EDITBOX.PROPERTIES?` 1–4, `EDITION.OPTIONS?` 1–7, `ENABLE.OBJECT` 1–2, `ENABLE.TIPWIZARD` 1, `ENTER.DATA` 1, `ERRORBAR.X?` 1–4, `ERRORBAR.Y?` 1–4, `EXTEND.POLYGON` 1, `EXTRACT?` 1, `FILE.CLOSE` 1–2, `FILE.DELETE?` 1, `FILL.AUTO` 1–2, `FILL.DOWN` 0, `FILL.GROUP?` 1, `FILL.LEFT` 0, `FILL.RIGHT` 0, `FILL.UP` 0, `FILTER?` 1–6, `FILTER.ADVANCED?` 1–5, `FILTER.SHOW.ALL` 0, `FIND.FILE?` 0, `FONT?` 1–2, `FONT.PROPERTIES?` 1–14, `FORMAT.AUTO?` 1–7, `FORMAT.CHART?` 1–18, `FORMAT.CHARTTYPE?` 1–4, `FORMAT.FONT?` 1–15, `FORMAT.LEGEND?` 1, `FORMAT.MAIN?` 1–14, `FORMAT.MOVE` 1–3, `FORMAT.NUMBER?` 1, `FORMAT.OVERLAY?` 1–14, `FORMAT.SHAPE` 1–5, `FORMAT.SIZE` 1–3, `FORMAT.TEXT?` 1–11, `FORMULA` 1–2, `FORMULA.ARRAY` 1–2, `FORMULA.FILL` 1–2, `FORMULA.FIND?` 1–12, `FORMULA.FIND.NEXT` 0, `FORMULA.FIND.PREV` 0, `FORMULA.GOTO?` 1–2, `FORMULA.REPLACE?` 1–11, `FREEZE.PANES` 1–3, `FULL` 1, `FULL.SCREEN` 1, `FUNCTION.WIZARD?` 1, `GALLERY.3D.AREA?` 1, `GALLERY.3D.BAR?` 1, `GALLERY.3D.COLUMN?` 1, `GALLERY.3D.LINE?` 1, `GALLERY.3D.PIE?` 1, `GALLERY.3D.SURFACE?` 1, `GALLERY.AREA?` 1–2, `GALLERY.BAR?` 1–2, `GALLERY.COLUMN?` 1–2, `GALLERY.CUSTOM?` 1, `GALLERY.DOUGHNUT?` 1–2, `GALLERY.LINE?` 1–2, `GALLERY.PIE?` 1–2, `GALLERY.RADAR?` 1–2, `GALLERY.SCATTER?` 1–2, `GOAL.SEEK?` 1–3, `GRIDLINES?` 1–7, `HIDE` 0, `HIDE.DIALOG` 1, `HIDE.OBJECT` 1–2, `HIDEALL.INKANNOTS` 1, `HIDEALL.NOTES` 1, `HIDECURR.NOTE` 1–2, `HLINE` 1, `HPAGE` 1, `HSCROLL` 1–2, `INSERT?` 1–2, `INSERT.MAP.OBJECT?` 0, `INSERT.OBJECT?` 1–13, `INSERT.PICTURE?` 1–2, `INSERT.TITLE?` 1–5, `INSERTDATATABLE?` 1, `JUSTIFY` 0, `LABEL.PROPERTIES?` 1–3, `LAYOUT` 0, `LEGEND` 1, `LINE.PRINT` 1–11, `LINK.COMBO` 1, `LINK.FORMAT` 0, `LIST.NAMES` 0, `LISTBOX.PROPERTIES?` 1–5, `MACRO.OPTIONS?` 1–10, `MAIL.ADD.MAILER` 0, `MAIL.DELETE.MAILER` 0, `MAIL.EDIT.MAILER?` 1–6, `MAIL.FORWARD` 0, `MAIL.LOGOFF` 0, `MAIL.LOGON?` 1–3, `MAIL.NEXT.LETTER` 0, `MAIL.REPLY` 0, `MAIL.REPLY.ALL` 0, `MAIL.SEND.MAILER?` 1–2, `MAIN.CHART?` 1–10, `MAIN.CHART.TYPE?` 1, `MENU.EDITOR?` 0, `MERGE.STYLES` 1, `MESSAGE` 1–2, `MOVE.BRK` 1–4, `MOVE.TOOL` 1–6, `NEW?` 1–3, `NEW.WINDOW` 0, `NEWWEBQUERY` 1, `NORMAL` 0, `OBJECT.PROPERTIES?` 1–2, `OBJECT.PROTECTION?` 1–2, `ON.DATA` 1–2, `ON.DOUBLECLICK` 1–2, `ON.ENTRY` 1–2, `ON.KEY` 1–2, `ON.RECALC` 1–2, `ON.SHEET` 1–3, `ON.TIME` 1–4, `ON.WINDOW` 1–2, `OPEN?` 1–17, `OPEN.LINKS?` 1–15, `OPEN.MAIL?` 1–2, `OPEN.TEXT` 1–17, `OPTIONS.CALCULATION?` 1–10, `OPTIONS.CHART?` 1–3, `OPTIONS.EDIT?` 1–11, `OPTIONS.GENERAL?` 1–14, `OPTIONS.LISTS.ADD?` 1–2, `OPTIONS.LISTS.DELETE` 1, `OPTIONS.ME?` 1–9, `OPTIONS.MENONO?` 1–5, `OPTIONS.SAVE?` 1–4, `OPTIONS.SPELL?` 1–12, `OPTIONS.TRANSITION?` 1–5, `OPTIONS.VIEW?` 1–18, `OUTLINE?` 1–4, `OVERLAY?` 1–12, `OVERLAY.CHART.TYPE?` 1, `PAGE.SETUP?` 1–30, `PARSE?` 1–2, `PASTE` 1, `PASTE.LINK` 0, `PASTE.PICTURE` 0, `PASTE.PICTURE.LINK` 0, `PASTE.SPECIAL?` 1–7, `PASTE.TOOL` 1–2, `PATTERNS?` 1–13, `PICKLIST?` 0, `PIVOT.ADD.FIELDS` 1–5, `PIVOT.FIELD` 1–4, `PIVOT.FIELD.GROUP?` 1–4, `PIVOT.FIELD.PROPERTIES?` 1–7, `PIVOT.FIELD.UNGROUP?` 0, `PIVOT.ITEM` 1–4, `PIVOT.ITEM.PROPERTIES` 1–7, `PIVOT.REFRESH` 1, `PIVOT.SHOW.PAGES?` 1–2, `PIVOT.TABLE.CHART?` 1–16, `PIVOT.TABLE.WIZARD?` 1–16, `POST.DOCUMENT?` 1, `PRECISION` 1, `PREFERRED` 0, `PRINT?` 1–17, `PRINT.PREVIEW?` 1, `PRINTER.SETUP?` 1, `PROMOTE?` 1, `PROTECT.DOCUMENT?` 1–7, `PROTECT.REVISIONS?` 0, `PUSHBUTTON.PROPERTIES?` 1–6, `QUIT` 0, `REMOVE.LIST.ITEM` 1–2, `REMOVE.PAGE.BREAK` 1–2, `RENAME.OBJECT` 1, `REPLACE.FONT?` 1–10, `RESET.TOOL` 1–2, `RM.PRINT.AREA` 1, `ROUTE.DOCUMENT` 0, `ROUTING.SLIP?` 1–6, `ROW.HEIGHT?` 1–4, `RUN?` 1–2, `SAVE` 0, `SAVE.AS?` 1–7, `SAVE.COPY.AS` 1, `SAVE.NEW.OBJECT?` 1, `SAVE.WORKBOOK?` 1–6, `SAVE.WORKSPACE?` 1, `SCALE?` 1–10, `SCENARIO.ADD?` 1–6, `SCENARIO.CELLS?` 1, `SCENARIO.DELETE` 1, `SCENARIO.EDIT?` 1–7, `SCENARIO.MERGE?` 1, `SCENARIO.SHOW` 1, `SCENARIO.SHOW.NEXT` 0, `SCENARIO.SUMMARY?` 1–2, `SCROLLBAR.PROPERTIES?` 1–7, `SELECT` 1–2, `SELECT.ALL` 0, `SELECT.CHART` 0, `SELECT.END` 1, `SELECT.LAST.CELL` 0, `SELECT.LIST.ITEM` 1–2, `SELECT.PLOT.AREA` 0, `SELECT.SPECIAL?` 1–3, `SEND.KEYS` 1–2, `SEND.MAIL?` 1–3, `SEND.TO.BACK` 0, `SERIES.AXES?` 1, `SERIES.ORDER?` 1–3, `SERIES.X?` 1, `SERIES.Y?` 1–2, `SET.CONTROL.VALUE` 1, `SET.CRITERIA` 0, `SET.DATABASE` 0, `SET.DIALOG.DEFAULT` 1, `SET.DIALOG.FOCUS` 1, `SET.EXTRACT` 0, `SET.LIST.ITEM` 1–2, `SET.PAGE.BREAK` 0, `SET.PREFERRED` 1, `SET.PRINT.AREA` 1, `SET.PRINT.TITLES?` 1–2, `SET.UPDATE.STATUS?` 1–3, `SHARE` 0, `SHARE.NAME?` 1, `SHEET.BACKGROUND?` 1–2, `SHORT.MENUS` 1, `SHOW.ACTIVE.CELL` 0, `SHOW.CLIPBOARD` 0, `SHOW.DETAIL?` 1–4, `SHOW.DIALOG` 1, `SHOW.INFO` 1, `SHOW.LEVELS` 1–2, `SHOW.TOOLBAR?` 1–10, `SORT?` 1–17, `SORT.SPECIAL?` 1–14, `SOUND.NOTE` 1–3, `SOUND.PLAY` 1–3, `SPELLING` 1–6, `SPLIT?` 1–2, `STANDARD.FONT?` 1–9, `STANDARD.WIDTH?` 1, `STYLE?` 1–2, `SUBSCRIBE.TO?` 1–2, `SUBTOTAL.CREATE?` 1–6, `SUBTOTAL.REMOVE` 0, `SUMMARY.INFO?` 1–5, `TAB.ORDER?` 0, `TABLE?` 1–2, `TEXT.TO.COLUMNS?` 1–14, `TRACER.CLEAR` 0, `TRACER.DISPLAY` 1–2, `TRACER.ERROR` 0, `TRACER.NAVIGATE` 1–3, `TRAVERSE.NOTES` 1–2, `UNDO` 0, `UNGROUP` 0, `UNGROUP.SHEETS` 0, `UNHIDE?` 1, `UNLOCKED.NEXT` 0, `UNLOCKED.PREV` 0, `UNPROTECT.REVISIONS` 0, `UPDATE.LINK?` 1–2, `VBA.INSERT.FILE?` 1, `VBA.MAKE.ADDIN?` 1, `VBA.PROCEDURE.DEFINITION?` 0, `VBAACTIVATE` 1–2, `VIEW.3D?` 1–6, `VIEW.DEFINE?` 1–3, `VIEW.DELETE` 1, `VIEW.SHOW?` 1, `VLINE` 1, `VPAGE` 1, `VSCROLL` 1–2, `WAIT` 1, `WEB.PUBLISH` 1–9, `WINDOW.MAXIMIZE` 1, `WINDOW.MINIMIZE` 1, `WINDOW.MOVE?` 1–3, `WINDOW.RESTORE` 1, `WINDOW.SIZE?` 1–3, `WORKBOOK.ACTIVATE` 1–2, `WORKBOOK.ADD?` 1–3, `WORKBOOK.COPY?` 1–3, `WORKBOOK.DELETE` 1, `WORKBOOK.HIDE` 1–2, `WORKBOOK.INSERT?` 1, `WORKBOOK.MOVE?` 1–3, `WORKBOOK.NAME?` 1–2, `WORKBOOK.NEW?` 1–3, `WORKBOOK.NEXT` 0, `WORKBOOK.OPTIONS?` 1–3, `WORKBOOK.PREV` 0, `WORKBOOK.PROTECT?` 1–3, `WORKBOOK.SCROLL` 1–2, `WORKBOOK.SELECT` 1–3, `WORKBOOK.TAB.SPLIT?` 1, `WORKBOOK.UNHIDE?` 1, `WORKGROUP?` 1, `WORKGROUP.OPTIONS?` 0, `WORKSPACE?` 1–16, `ZOOM?` 1

