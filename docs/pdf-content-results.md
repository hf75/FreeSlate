# PDF content program checks

Scope covers the stored PDF instructions of both editions. The validation report exposes an operator histogram in `ContentOperators` and role counts in `ContentPrograms`. A page with several Contents streams has one program. Each stream still has its own source offset and lexical boundaries. A procedure used on two pages can produce two different results.

## Resource selection

* ISO 32000-1, 7.8.3 and 8.10.2. A legacy form without local resources uses the resources of the page, including inherited page tree entries. An intermediate form does not replace that page. PDF 1.0 and 1.1 use page names even if a form supplies a dictionary. PDF 2.0 requires local form resources. Validation reports an omission even if a fallback can display the file.
* ISO 32000-1, 9.6.5 and ISO 32000-2, 7.8.3 and 9.6.4 with EC3 correction 128. For Type 3 in the older edition, consult the font and then the page. PDF 2.0 checks the glyph stream first. Stop at the first whole dictionary, including an empty one. Different callers can supply different page dictionaries. This rule also applies during optional content and Annex Q inspection.
* A stored appearance uses form XObject rules. AcroForm default resources support the generation of variable text. Alternate and print-only appearances, rollover and down states, state dictionaries and widget icons receive independent checks on the owning page. A shared stream used as both an icon and an appearance is counted in both roles.

## Coverage and limits

A validation pass follows calls in hidden layers, invisible and clipping text, tiling cells and mask groups. It checks operand types, version thresholds, compatibility sections, nested graphics state, resource selection and invocation cycles. A nested glyph cannot reset an enclosing uncoloured pattern's restriction. In Annex Q inspection, the caller's graphics state at Do matters even when the new form later changes its own alpha. A declaration cycle alone does not establish a recursive call. An unreadable branch produces a diagnostic and independent siblings remain eligible. The Annex A fixture records all 73 operator tokens, including inline image delimiters and the two Type 3 width operators. The old fill spelling F is reported separately for PDF 2.0.

`Suppressed` counts invocations inspected despite a display condition. `Additional` includes the states, icons and nested uses outside the active appearance. `Detached` indicates a syntax scan without an actual invocation, with state propagated for nested calls. A missing caller can leave a font or colour space indeterminate. An unresolved inherited name is then a limitation. An explicit local dictionary can establish that a name is missing. Counts may overlap. `Finished` describes traversal, including programs that produced diagnostics. It does not certify valid output.

For XFA files, validation uses the stored PDF pages even when the viewer will lay out a new set of sheets. A missing Q on an otherwise empty original page is a paired regression case.

The validator caps program entries at eight million and charges up to 1 GiB of decoded instructions across repeated calls, in addition to the decode budget, nesting, operator and object limits. Additional appearance visits have a limit of one million per page. Exhausted limits invalidate any inference of complete coverage. External programs remain unopened. No scripts or external PostScript execute.

## Results

A deterministic two-page generator created 192 documents. PyMuPDF 1.28.2 and pypdf 6.13.2 provided independent stream checks. The call inventory agreed on 384 pages, 2,112 decoded streams and 23,232 operations across 5,376 uses. These comprised 384 page programs, 2,304 form calls, 384 masks, 384 patterns, 768 glyph procedures and 1,152 appearance uses. The checks found all 120 deliberately missing bindings and all 192 missing required resource dictionaries.

The 6,512-file comparison examined 26,924 pages. The separate inventory checked 81,662 annotations and agreed on 1,840 distinct appearance streams in six files. The content changes left outcomes and diagnostic code counts unchanged versus the edition checkpoint. The corpus supplied 65,997,712 operator occurrences across 66 distinct tokens. Synthetic cases exercise the remaining tokens.

| Role | Started | Finished | Suppressed | Additional | Detached | Distinct streams within role |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Page | 26,892 | 26,892 | 0 | 0 | 0 | 28,099 |
| Form | 1,649 | 1,649 | 3 | 735 | 1 | 1,479 |
| Pattern | 275 | 275 | 0 | 0 | 0 | 217 |
| Appearance | 2,333 | 2,333 | 0 | 1,171 | 0 | 1,840 |
| Type 3 | 13,280 | 13,280 | 0 | 0 | 478 | 1,011 |
| Soft mask | 139 | 139 | 0 | 0 | 0 | 88 |
| Total by role | 44,568 | 44,568 | 3 | 1,906 | 479 | 32,734 |

## Pixel probes

The fixture places different solid colours behind the same resource name. At 72 dpi one interior sample distinguishes page (red), font or enclosing form (green), procedure (blue) and no mark (white). All 16 FreeSlate samples agreed with the edition rules and the chosen no-mark recovery for unresolved names. Six PyMuPDF samples and eight Poppler 26.11.0 samples differed. These probes are specific to lookup precedence. Some deliberately omit a required name. They do not measure general rendering quality.

| Case | Expected | MuPDF | Poppler |
| --- | --- | --- | --- |
| 1.7 procedure, local font | Green | Green | Blue |
| 1.7 procedure, no font resources | Red | Red | Blue |
| 1.7 or 2.0 empty font, no local procedure resources | White | White | Red |
| 2.0 procedure, local font | Blue | Green | Blue |
| 2.0 procedure, no font resources | Blue | Red | Blue |
| 2.0 empty procedure dictionary, local font | White | Green | Green |
| 1.7 nested form without resources, page has the name | Red | Green | Green |
| 1.7 nested form with empty resources or missing page name | White | Green | Green |

## Reproduce

Use the current Release PdfCheck build and the same corpus prefix as the comparison report.

```powershell
python -B tools/PdfCheck/program_context_compare.py --out artifacts/pdf/physical-contexts.json
python -B tools/PdfCheck/appearance_inventory.py artifacts/pdf/physical --out artifacts/pdf/physical-appearance-check.json
python -B tools/PdfCheck/resource_samples.py
```

## Operator inventories in Annexes A and B

Run `python -B tools/PdfCheck/annex_operators.py` with the local source editions. The comparison reads the operator columns from the supplied PDFs, checks the catalog references against the original tables, and prints only counts and issue numbers. Seven visually blank reference cells for text state in PDF 1.7 retain working links to the page containing table 105. The PDF 2.0 audit applies the EC3 corrections for BMC, BT and c (108, 541, 75) and for the lowercase if operator (269).

Both editions have 73 content tokens and 42 calculator operators. `test_operator_annex.py` supplies valid examples for both versions, counts repeated operations exactly and includes decoys inside comments, strings and inline image samples. The Type 3 encoding and inline length are varied separately. `test_calculator_annex.py` sends 4,423 isolated expressions through `PdfCheck calculator`. The comparisons cover 9,769 numeric results and 75 expected error responses. The raw stack results are evaluated before output interval clipping. Full PDF tests separately exercise the clipped colour values. The semantics checks use the operator definitions in the [PostScript Language Reference, third edition, chapter 8](https://www.adobe.com/jp/print/postscript/pdfs/PLRM.pdf#page=522) within the restricted PDF language.
