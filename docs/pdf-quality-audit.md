# PDF source and implementation audit

The local source comparison reconciles 21,501 registered locations against the Adobe PDF 1.7 edition and ISO 32000-2:2020 with Errata Collection 3 (EC3). One location retains a limitation for a device-dependent PostScript lookup. Cases that depend on evidence from a producer or archive require that evidence to reach a decision. The number of individual requirements in either edition remains unknown. A single conditional sentence, table row or procedure can need multiple independent tests.

## Reproduce the comparison

Run from the repository root with the local source files, cached public errata and the dependencies of [iso_index.py](../tools/PdfCheck/iso_index.py).

```powershell
python -B tools/PdfCheck/iso_quality.py --check-captions --out artifacts/pdf/quality-audit
```

[The audit](../tools/PdfCheck/iso_quality.py) checks the source locations, corrected section and table numbers, markup and supplement references, the cached errata index and the [review assignments](../catalog/format/pdf/review.tsv). The optional output contains identifiers, coordinates and counts. Keep it local. The [chapter report](pdf-chapters.md) separately tracks executed test evidence.

| Source pass | PDF 1.7 | PDF 2.0 with EC3 |
|---|---:|---:|
| Section locators including defined terms | 825 | 1,033 |
| Table captions including annexes | 392 | 444 |
| Numbered algorithm headings | 7 | 16 |
| Other explicit algorithm headings | 6 | 6 |
| Text blocks with selected conditions or defaults outside the modal search | 333 | 481 |

The EC3 and cached public indexes share 358 issue numbers. Seven occur only in EC3 and 16 only in the public index. Match corrections by issue and location. The public index includes entries with other approval states. The [EC3 mapping](../catalog/format/pdf/ec3-locations.tsv) retains 17 changes to section and table identifiers, including four added tables.

## What the extra search found

**Type 2 functions.** Tables 38 and 40, clauses 7.10.1 and 7.10.3, define the order of input restriction, exponentiation, interpolation and optional output restriction. EC3 issue 30 changes the domain conditions. A negative fractional exponent must satisfy both restrictions. The original implementation rejected a finite result when an intermediate power exceeded the host numeric range. For example, at an input of 2 and an exponent of 1024, a component with endpoints 0 and 1 and output interval [0, 1] must yield 1. With an endpoint of 1/8 and no output interval the result is 2 to the power 1021. The [reader](../src/FreeSlate/Pdf/Functions.cs) now scales extreme powers before clipping. [Regression tests](../tools/PdfCheck/test_function_clipping.py) compare signs, flat components, undeclared ranges, underflow, zero and excluded inputs in both editions. A genuinely unrepresentable result without an output interval still fails.

**Algorithms.** `algorithms.tsv` links all 35 explicit headings to rules in the same clause. Seven PDF 2.0 headings have no location markers in their clause. They are algorithms 1, 4, 5, 8, 9, 11 and 12 in clause 7.6. A keyword-only pass would miss them. The six other headings in each edition concern appearance streams, measurement formatting, player choice, software identification, version comparison and Web Capture URLs. A clause link establishes where to look for evidence. It leaves individual steps and implicit formulas to be checked separately.

**Conditions.** `conditions.tsv` lists blocks containing selected conditional or default terms without any of the eleven modal markers. Blocks touching EC3 deletions are left to the correction inventory. The 814 hits span 449 edition and clause pairs and include examples and fragments split by page layout. Chapters 8, 12, 7 and 11 have the largest shares with 139, 133, 108 and 98 blocks respectively. Spot checks included negative version numbers in [MediaVersions.cs](../src/FreeSlate/Pdf/MediaVersions.cs), default ports and path segments in [CaptureUrl.cs](../src/FreeSlate/Pdf/CaptureUrl.cs), page transition defaults in [ViewerPreferences.cs](../src/FreeSlate/Pdf/ViewerPreferences.cs) and the function example above. Each block has at least one rule for its enclosing clause. The search does not classify the semantics of every hit.

## Table evidence

`captions.tsv` distinguishes a caption's own rule links from all direct rules in its clause. An initial 61 captions had no same-clause link in the assigned review record. The follow-up added relevant tests to 45 records covering 46 captions. For instance, Tables 182 and 185 now point to the geometry tests for ink annotations, including the PDF 2.0 path precedence rule. PDF 1.7 Tables 148 and 149 share a record.

The following 15 captions retain cross-clause links or context. The `--check-captions` switch rejects unexplained indirect links and checks the named cross-references for those exceptions.

| PDF 1.7 | PDF 2.0 | Evidence or reason |
|---|---|---|
| 27 | 27 | The recipient dictionary examples are in `recipient-write` and `recipient-s3`. |
| 129 | 127 | `screen-numbers` and `screen-threshold-data` exercise the listed halftone types and storage. |
| 242 | 245 | `fdf-catalog-envelope` and `fdf-header` cover the FDF root and version. |
| 273 | 284 | `media-data` and `media-section` exercise the two clip subtypes. Language fallback alone would miss this distinction. |
| 360, 361 | — | The box colour and style tables follow the printer's marks heading on PDF pages 638–639. The operative box style rules belong to 14.11.2.2. |
| — | 35 | EC3 issue 322 makes this type summary informative. |
| — | 323a | The caption and supplement marker identify issue 156. The following entries under 13.6.4.7 link the actual U3D, PRC and STEP checks. |
| — | L.1 | Legend for the following structure table. |
| — | O.1, O.2 | Issue 700 renumbers the two fragment tables. The parameter rules remain under O.2.1 and O.2.2. |

## Technical boundaries by role

| Role | Concrete boundary | Evidence and consequence |
|---|---|---|
| File validation | Private dictionary types in §7.3.7 of both editions and historical tags in PDF 1.7 §14.6.1 | [Registration checks](pdf-registration-closure.md) support decisions by role and exact name, including declarations bound to the entire source. Missing historical evidence leaves exact checking incomplete. A public prefix alone only identifies a namespace. |
| File validation and output | PDF 1.7 §8.8.2 | [The font audit](pdf-postscript-closure.md) inspects resource inventories, derives names and follows bounded conditional paths. Unproved dynamic font use in mixed inventories remains a file-level limitation. The writer emits a flattened page without executing, transferring or installing source programs. |
| Writer and reader | PDF 2.0 §7.7.4 and §7.11.3 | [Payload name checks](pdf-wrapper-closure.md) cover the name tree and each name field separately. Independently authored files require the original name declaration and reliable evidence of name choice. An opaque spelling alone leaves the audit incomplete. |
| Writer | Coordinated incremental edits | [IncrementalCopy.cs](../src/FreeSlate/Pdf/IncrementalCopy.cs) refuses page geometry changes on signed or XFA files. The signed form update path has its own restrictions under `revise-signed`. |
| Reader and renderer | Numeric and allocation budgets | [Functions.cs](../src/FreeSlate/Pdf/Functions.cs) limits interpolation visits to 1,048,576. The [Skia blend projection](../src/FreeSlate.Skia/PdfBlendEndpoints.cs) limits scale to 16,384 pixels per side and a target of 40 million pixels. Check the actual rendering path and output resolution. |
| Viewer | Host actions and media | [ActionHost.cs](../src/FreeSlate/Pdf/ActionHost.cs) requires the application to opt in to non-local handling. [MediaInputs.cs](../src/FreeSlate/Pdf/MediaInputs.cs) bounds supplied data to 128 MiB and 1,024 entries. Device support also depends on the selected host. |
| Review | External standards and product semantics | The [reference register](../catalog/format/pdf/references.tsv) has 68 applied, 79 limited, 9 external and 6 passive entries across editions. These classifications concern the referenced standards and their application in particular product paths. |

`signals.tsv` gives file and line numbers for explicit refusals, limitation diagnostics, warning additions and resource messages in the PDF sources, Skia PDF files and files named by the requirement register. Its roles come from all rules for that file. A line may match multiple patterns or protect against an invalid operation. Silent fallbacks and indirect calls can escape this search. Check each signal in context before treating it as a product defect.

### Source inventory for the integrated build

The scanner visited 577 source files. It matched 1,312 distinct lines in 392 files. A line can have multiple signals. The 1,391 matches consist of 910 resource or budget messages, 320 refusal paths, 80 warning additions and 81 uses of the limitation category. Some uses simply read an existing severity, such as a writer refusing to sign a document after an incomplete check. The generated list is an index for investigation. The boundaries below group the execution paths by what the caller can change.

| Boundary | What to check | Source examples |
|---|---|---|
| Input, history and report size | Distinguish repaired indexes, old revisions that cannot be reconstructed, decode budgets and retained diagnostic counts. A larger report cannot repair a missing revision or expand the decode budget. | [RevisionValidation](../src/FreeSlate/Pdf/RevisionValidation.cs), [Validation](../src/FreeSlate/Pdf/Validation.cs) |
| Files outside the document | Stream bindings, external appearances, reference pages and thumbnails require available, correctly identified bytes. An unused form may need inherited resources from an invocation. | [ExternalStreams](../src/FreeSlate/Pdf/ExternalStreams.cs), [UnusedForms](../src/FreeSlate/Pdf/UnusedForms.cs) |
| Extensions and document requirements | Unrecognized filters, JBIG2 extensions, unsupported versions, undeclared operations and unmet presentation requirements can prevent a complete check. | [EditionValidation](../src/FreeSlate/Pdf/EditionValidation.cs), [FilterDeclarations](../src/FreeSlate/Pdf/FilterDeclarations.cs), [JbigValidation](../src/FreeSlate/Pdf/JbigValidation.cs) |
| Signatures and access rights | Credentials, signed byte coverage, revision history, seed rules, attributes, policy evidence and timestamps are separate checks. Local evidence can resolve only the conditions it covers. | [SignatureValidation](../src/FreeSlate/Pdf/SignatureValidation.cs), [AppliedSeed](../src/FreeSlate/Pdf/AppliedSeed.cs) |
| Text, images and print | Distinguish absent or damaged fonts, CMaps and Type 3 programs from sample budgets, unusual profiles, overprint approximations and reduced group resolution. A chosen proof device records a viewing condition. | [Local font checks](../src/FreeSlate/Pdf/PdfLocalFonts.cs), [ImagePayloadValidation](../src/FreeSlate/Pdf/ImagePayloadValidation.cs), [Overprint](../src/FreeSlate/Pdf/Overprint.cs) |
| Navigation, annotations and forms | Circular actions, remote destinations, external markup, unknown field types, missing appearances and script-dependent XFA bindings can leave actions or displays unresolved. | [NavigationValidation](../src/FreeSlate/Pdf/NavigationValidation.cs), [FormValidation](../src/FreeSlate/Pdf/FormValidation.cs), [XfaValidation](../src/FreeSlate/Pdf/XfaValidation.cs) |
| Embedded formats, media and accessibility | Availability of a poster or an appearance does not establish full 3D, audio, video, measurement or lexicon support. Test each payload and its intended host separately. | [ArtworkValidation](../src/FreeSlate/Pdf/ArtworkValidation.cs), [MeasurementValidation](../src/FreeSlate/Pdf/MeasurementValidation.cs), [StructureLexicons](../src/FreeSlate/Pdf/StructureLexicons.cs) |
| Writing and release | Incremental copying, FDF imports, changes to signed data, redaction and print output have separate refusal paths. A withheld write protects the destination when prerequisites fail. | [IncrementalCopy](../src/FreeSlate/Pdf/IncrementalCopy.cs), [FdfAnnotationRevision](../src/FreeSlate/Pdf/FdfAnnotationRevision.cs), [SignatureWriting](../src/FreeSlate/Pdf/SignatureWriting.cs) |
