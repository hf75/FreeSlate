# Legacy PostScript XObjects

FreeSlate omits imported PostScript programs from display, static PDF copies and flattened print output. It can also inspect one source program without running it. The decision for a particular file depends on both the selected bytes and the list of fonts available where the program occurs.

## Which requirement applies?

| Role | Scope | Behaviour |
| --- | --- | --- |
| PDF 1.7 file | ISO 32000-1 §§8.8.1–8.8.2, Tables 87 and 88 | A legacy program may be declared by `/Subtype /PS` or by `/Subtype /Form` with `/Subtype2 /PS`. The fragment may access listed Type 1 and TrueType fonts by their BaseFont names with `findfont`. Other listed font types are excluded. The recommendation concerning PDF procedure sets is separate. |
| Reader and renderer | ISO 32000-1 §8.8.2 | [Do processing](../src/FreeSlate/Pdf/Interpreter.cs) recognises both declarations, including on hidden layers. Neither enters the PDF painting interpreter. Unknown XObject subtypes still generate diagnostics. |
| PostScript output | ISO 32000-1 §8.8.2 and informative Annex K | Replacing a call by the source fragment is optional. [FreeSlate's writer](../src/FreeSlate.Skia/PdfPostScript.cs) emits a fixed Level 3 job containing one opaque RGB image per page. It supplies no source font bindings, executable fragments or device procedures from the PDF. |
| Static PDF output | [Visual copy contract](pdf-static-results.md) | Both output editions preserve the visible drawing while omitting both language-level program streams. This check covers newly generated visual copies. An incremental save can retain earlier revisions and their original bytes. |
| PDF 2.0 file | ISO 32000-2:2020 with EC3, §8.8.1 and Table 86 | Only image and form XObjects are defined. Both legacy declarations produce `xobject.postscript`. The PDF 1.7 font assessment and fragment extraction are unavailable. |

Both editions' Annex B.4 concerns conditional operators in Type 4 calculator functions (§7.10.5). The [calculator controls](../tools/PdfCheck/test_calculator_annex.py) exercise that restricted language independently. The calculator never runs a PostScript XObject.

## Source assessment

[InspectPostScriptResources](../src/FreeSlate/Pdf/PostScriptResources.cs) reports the selected source and a `FontAssessment`. The same information is available from `PdfCheck ps-resources file.pdf 1 2 Direct` for the page-one resource named Direct at LanguageLevel 2. The result exposes counts, an optional reason code and, when available, a zero-based offset into the decoded program. Token references remain advisory because they can occur inside an unused procedure.

| Status | Evidence for the font restriction | Checked extraction |
| --- | --- | --- |
| `Checked` | All modelled paths use only uniquely resolved, permitted listed BaseFont targets. A path may make no lookup. | Allowed with copy rights |
| `NoOtherFontKinds` | The current list is empty or contains only eligible types. This settles the exclusion even if the program itself is opaque. | Refused |
| `OtherListedFont` | An unconditional `findfont` in the checked prefix targets another listed type under standard operator bindings. Validation reports `postscript.fontKind` as an error. | Refused |
| `Unresolved` | Other kinds are possible and the static check lacks evidence. Validation reports `postscript.fontUseUnresolved` as a limitation. | Refused |

The [resource audit](../src/FreeSlate/Pdf/PostScriptAudit.cs) checks both the primary stream and its Level1 alternative for every inspected scope. Reusing an XObject map does not reuse the answer from another font map. The inventory includes direct Type 3 font dictionaries and fonts without a BaseFont. Multiple master instances are Type 1 fonts under Table 110 and §9.6.2.3. Lookup uses the exact declared instance name. A resource key alone does not establish a match.

The [bounded analysis](../src/FreeSlate/Pdf/PostScriptListedFonts.cs) tracks literal constants, stack operations, name conversion, string slices, six-number matrices, selection and graphics state saves. It checks immediate `if` and `ifelse` blocks. A known Boolean selects its arm. The checker resolves all six comparisons on known signed 32-bit integers, plus equality and inequality for known Booleans or names. It keeps real operands, mixed types and unknown values undecided.

An unknown comparison requires both outgoing states to agree or admit a conservative merge. Two distinct permitted names can merge into a value known to be eligible. When all alternatives resolve to uniquely listed, forbidden types, a subsequent unconditional `findfont` is an error. Discarding the merged name makes no lookup. One potentially forbidden arm is insufficient for an unconditional error.

The scanner caps each program at 4 MiB, 250,000 tokens and 2,048 entries per reference list. The font analysis bounds operand and constant counts at 128 each, saved graphics states at 64 and conditional nesting at 24. It has an independent budget of one million work units. File validation allows 64 resource scopes, 64 program visits and 8 MiB of decoded program data. Skipped scope inventories produce `postscript.scopeLimit`. Unavailable bytes, restricted copying and exhausted program checks leave a potentially mixed inventory incomplete.

[ReadPostScriptXObject](../src/FreeSlate/Pdf/PostScriptFragment.cs) is a separate, passive byte API. It selects a supplied Level1 replacement only for a known Level 1 target. An unavailable external stream fails extraction. Embedded external data and its filters are honoured. Neither this API nor the stricter `ReadPostScriptWithListedFonts` authorises running the returned bytes.

## Evidence and remaining limit

All 15 [paired tests](../tools/PdfCheck/test_ps_closure.py) passed. One test covers a 48-program grid. Three conditions combine with four names on each side, covering an allowed BaseFont, a disallowed composite font, an unknown name and a resource key. The independently calculated sets give nine permitted results, nine unconditional errors and 30 unresolved results.

A second grid tests 25 comparisons with both branch orders. The 50 programs produced 20 permitted results, 20 unconditional errors and 10 unresolved cases. A separate control verifies that two possible forbidden targets cause an error only when the program actually requests the merged font name. Both tests exposed gaps in the earlier checker. Additional controls cover shared scopes, Type 3 glyph resources, language selection, copy rights, missing external data, hidden calls and malformed subtypes.

The print test compared the **entire job** from a plain page with jobs containing device-dependent programs and mixed font types. All four combinations of the two legacy XObject declarations and the ordinary and simulated press paths matched the reference byte for byte. A visible colour change produced different job bytes on both paths. The static export tests used strict pypdf parsing on all four copies, found no source program marker in decompressed streams and verified the expected colour with MuPDF. No test invokes a PostScript interpreter.

**Remaining file-side limit.** An imported program can select one of two font names according to whether the target advertises a duplex option. A mixed inventory with such a selection remains incomplete. Neither an isolated print job nor evidence from one device establishes every possible use of that original program. This limitation belongs to assessment of the input file. FreeSlate's output paths do not delegate that selection to a device.

## Checking a recorded invocation

The [font log API](../src/FreeSlate/Pdf/PostScriptFontLog.cs) checks a record supplied by a trusted external monitor. It does not interpret PostScript. Use `document.AuditPostScriptFontLog(log)` or pass one JSON record on standard input to `PdfCheck ps-font-log file.pdf`. If the selected program uses an external stream, supply its encoded bytes with `--external object generation file`.

The record identifies the entire PDF and the selected decoded program by SHA-256, with the page, XObject path, language level and program object number. For each observed font, report the exact resource key, font object number and lookup name. Use null for a direct font dictionary's object number or an unobserved lookup name. Names are decoded byte values without a leading slash. `Complete` declares whether the monitor recorded every listed-font use in that invocation. Protect the record independently. The digests bind it to the input but cannot authenticate its author.

| Exit | Interpretation |
|---|---|
| 0 | All reported bindings for this invocation were resolved and no prohibited use was recorded. |
| 1 | A recorded use or an unconditional static lookup targets a prohibited listed font. Check `Completed` and `ConflictingEvidence` as well. |
| 2 | Invalid input, mismatched source or program, missing access rights or unsupported edition. |
| 3 | The record is partial or at least one reported binding could not be established. |

The [five paired controls](../tools/PdfCheck/test_ps_font_log.py) model different width-dependent decisions from the same PDF, resolve font identities independently using pypdf and check stale, ambiguous, contradictory and incomplete records. They use synthetic observations. No device or interpreter is required. The result applies only to the reported invocation. It leaves the document verdict and extraction policy unchanged.

## Reproduction

The accompanying regression run passed 84 additional tests covering PostScript, graphics resources, calculator functions, CID and Type 3 fonts, layers and external streams. Run both groups from the repository root with a Release build and the usual PdfCheck test dependencies.

```powershell
$env:PDFCHECK_DLL = (Resolve-Path tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll).Path
$env:FREESLATE_PDF_REUSE = "1"
Set-Location tools/PdfCheck
python -B -m unittest -v test_ps_closure test_ps_font_log
python -B -m unittest -v test_ps_audit test_ps_fragments test_ps_listed test_ps_operands test_ps_resources test_postscript test_graphics_resources test_calculator_annex test_cid_binding test_glyph_programs test_layer_usage test_external_streams
```
