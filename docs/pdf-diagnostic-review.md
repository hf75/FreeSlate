# PDF diagnostic follow-up

The review on 20 December 2026 examined the 21 incomplete reports from the local 32-file specification set. Eight files had a cause other than font substitution. The first comparison used the original font selection and reporting behaviour, before local font metric checks were integrated. The documents, profiles and generated reports stay outside the source tree.

## Repeating a check

Run the ordinary check first. Use an expanded report for truncation and supply a local proof device only when that output condition is relevant.

```text
PdfCheck validate input.pdf
PdfCheck validate-with-options input.pdf 32768
PdfCheck validate-with-options input.pdf 32768 device.icc
```

An optional final argument selects a font directory or `system`. Use `-` instead of a profile when only the font source changes. The corresponding API is `PdfDocument.ValidateWithOptions(stream, options)`. Options apply to the current revision. Historical reports have their own bounded budgets.

`Completed` describes inspection coverage. A complete inspection can find violations. Exit code 1 means at least one error, including an omitted error. Exit code 3 indicates incomplete inspection without a detected error. Exit code 2 covers invalid arguments and unusable local input. Exit code 0 means no violations were detected by the implemented checks.

## Resource recheck

The [replay script](../tools/PdfCheck/quality_resources.py) selects the 21 incomplete reports in the earlier specification manifest. It verifies the SHA-256 before and after each run, checks every page and compares error counts by clause, code, page and object against both the baseline and the current ordinary report. It also checks the proof profile digest, retained findings, object counts and unverified advances. A local profile is applied only to the seven previously identified unprofiled CMYK inputs.

Set `$reports` to an array of the current generated, external and specification JSONL files from the same build. Set `$proofPath` to the bidirectional CMYK profile and `$extraFonts` to a trusted local directory containing licensed Myriad Pro Bold and Semibold. The recorded run used the RSWOP profile identified below. The fonts and the source documents remain local.

```powershell
$env:PDFCHECK_DLL = (Resolve-Path tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll).Path
python -B tools/PdfCheck/quality_resources.py artifacts/pdf/limits9final-spec.jsonl --root spec --profile $proofPath --fonts "$env:SystemRoot/Fonts" $extraFonts --corpus @reports --require-complete --out artifacts/pdf/resource-review.json
python -B tools/PdfCheck/quality_font_sample.py artifacts/pdf/limits9final-spec.jsonl artifacts/pdf/resource-review.json --profile $proofPath --fonts "$env:SystemRoot/Fonts" $extraFonts
```

The combined totals count a file only once by digest. `--require-complete` fails if a file is still incomplete. For the separate exact-name audit pass the same `--registered-names` policy to ordinary validation and to the replay. Use the resulting strict manifests in `$reports`. Missing historical evidence can leave this independent check open.

| Recheck of the same 21 inputs | Completed | Completed without detected violations | Incomplete with errors | Incomplete without detected errors |
|---|---:|---:|---:|---:|
| Initial baseline, ordinary settings | 0 | 0 | 16 | 5 |
| Earlier review, ordinary settings | 11 | 5 | 10 | 0 |
| Earlier review, system inventory, 32,768 findings and selected proof device | 17 | 5 | 4 | 0 |
| Current build, ordinary settings | 13 | 5 | 8 | 0 |
| Current build, two trusted directories, 32,768 findings and selected proof device | 21 | 5 | 0 | 0 |

All 9,388 pages were examined in the last run. Sixteen inputs retained their violations. The other five were PDF 2.0 examples with externally supplied Helvetica outlines. These five also passed with an isolated inventory containing only the viewer's redistributable fonts. In that run Arimo CF supplied 489 matching advances. One inkless space fell outside the width interval. Its explicit zero MissingWidth determines placement. The local width differs by 277.832 units and is separately recorded in the report.

The previous explicit run found 59 unverified draws on eligible faces. The current run measured 3,115,567 matching advances, 59 uses fitted to an independent standard ink box, one inkless space and zero unverified draws. Counts include repeated invocations. The transformed uses are reported separately from matches in the original face. See [local font evidence](pdf.md#local-fonts-and-diagnostic-resources) for the meaning of the counters.

### Resolution of the four original gaps

| Pages | Evidence on the current build |
|---:|---|
| 756 | Two ArialMT draws and one TimesNewRomanPSMT draw of code 183 have declared advances of 278 and 250 units respectively. The standard Helvetica and Times-Roman widths agree. The fitted punctuation retains the raw discrepancy and original code. The larger capacity retains 21,798 issues. |
| 1 | The PDF 2.0 Helvetica dictionary omits required metrics. All 107 draws could be measured using standard recovery. The file still has four errors, including `font.requiredMetrics`. |
| 186 | Six centred dots and 50 macrons use the measured Helvetica boxes. The reader keeps their standard advances and original encoding assignments. |
| 1,023 | The local Myriad Pro Bold and Semibold faces account for 639 and 115 matching draws respectively. Standard metrics cover legacy Helvetica. The proof device is explicit. |

The [independent sample](../tools/PdfCheck/quality_font_sample.py) matches 917 character origins across ten pages against PyMuPDF. The maximum difference was below 0.0005 pt. It also checks for ink in all 56 expected Helvetica boxes at 288 dpi. The 756-page document restricts copying. Three relevant pages were checked in memory with `--check-view`, without any exported image, text or HTML. The synthetic [raster controls](../tools/PdfCheck/test_standard_glyph_fit.py) use the bundled fonts and compare the ink edges against published measurements.

A local metric match establishes neither authorship nor identical outlines. The original source documents were left unchanged.

## Findings beyond the original report

The 756-page file retained 8,192 distinct findings at the default limit. A second run at 32,768 retained the same first 8,192 entries and 13,615 more, with no truncation. The original 13,628 omitted attempts included repeated reports. After saturation the reader stops extending its deduplication set. The additional distinct findings were as follows.

| Category | Additional findings |
|---|---:|
| Structure attribute owner | 12,561 |
| Structure attribute applicability | 870 |
| Filter trailing data | 92 |
| Missing owner name | 74 |
| Font substitution | 9 |
| Table span and Unicode mapping | 6 |
| Image byte count and indexed palette size | 3 |

Across the full report, the 20,444 attribute-owner findings concern 10,222 structure elements. Independent PyMuPDF lookups of `A/O`, `A/Height`, `A/Width` and `S` confirmed an owner of `Table` with integer height and width on 9,083 `TD` and 1,139 `TH` elements. The lookups establish what was stored. They do not independently adjudicate the implementation's interpretation of each clause.

`IssueCapacity` accepts 1 through 65,536. `OmittedIssueGroups` counts omitted attempts by clause, code and severity, retaining the first page and object when known. After 128 categories the remaining categories share an `Other` bucket per severity. Any omission leaves coverage incomplete.

## Colour and XMP

PyMuPDF found no catalog or page output intents in the seven files with unprofiled DeviceCMYK, covering 1,145 pages. A separate run used the local RSWOP CMYK device with SHA-256 `48d1cfdccf06dabfecf0c2b535eacd8a5f49560f0182691cdd713b6389a30510`. This is a chosen proof condition. The author's intended printing condition remains unknown. The reader requires usable ICC transforms in both directions and records the selected profile fingerprint. Ordinary validation continues to report unprofiled conversion.

One of these files had two unreadable metadata streams. PyMuPDF and pypdf independently returned identical decoded bytes for each packet, of lengths 3,123 and 36,743. Python ElementTree rejected both at line 1, column 0. FreeSlate reported both XML errors at its one-based column 1. The catalog fallback retains a separate warning with the stream number. XML depth or node exhaustion still leaves inspection incomplete.

All eight reruns examined every page and retained a `ViolationsFound` outcome. The only remaining limitations in those runs were font substitutions.

An additional stress check applied the proof device to the 756-page file. Page 745 uses a stencil pattern with an underlying three-component ICC space. An initial one-component value caused the proof transform to fail before the first explicit pattern colour. Initialising all underlying components restored inspection of all 756 pages. Two trailing-data findings remained on page 745. With the local metric checks available in this second comparison, two of the nine original substitution warnings remained and the expanded report retained 21,800 findings. Local font availability can change these counts.

The [paired controls](../tools/PdfCheck/test_quality_diagnostics.py) use original synthetic inputs, including a separate annotation appearance, the stencil pattern, an error hidden behind a warning and a metadata resource limit.
