# PDF annotations, discussions and print marks

This review covers the file, reader and interactive roles of ISO 32000-1 clause 12.5 and ISO 32000-2 clause 12.5 with Errata Collection 3. It includes the associated controls for 3D and rich media in chapter 13, optional content in 8.11 and print marks and stored trap networks in 14.11. The tests use synthetic documents and a local comparison set. No source comments, usernames or licensed page extracts are distributed.

## What is checked

| Input | Check and observable result |
|---|---|
| Page annotations | Resolve page membership, page numbers, rectangle, flags, name uniqueness, language, opacity, blend, borders, effects and layer membership. Index the whole page before following references. Count repeated references separately. |
| Appearance programs | Count the normal, rollover and down slots independently, including state maps, and check each distinct program. A stored appearance is a form with a box, optional matrix, resources and valid content. The [program report](pdf-content-results.md) covers invoked and dormant programs, unresolved references and distinct streams. |
| Markup | Validate author and title, paragraph separators, rich text, reply links, cycles, reciprocal popup ownership and state transitions. A group's primary supplies the shared content and colour. A stored popup linked to a subordinate can still have a valid back reference. |
| Subtype details | Check link targets and highlighting, variable text instructions, line leaders and captions, square and circle insets, point lists, line ends, ink curves, text markup quadrilaterals, stamp intents, caret symbols, files, sound, movie, screen and widget entries. In PDF 2.0 the earlier array stays required even when Path takes precedence (correction 444). |
| Redaction and watermark | Inspect the overlay form program separately. Check a replacement colour and default text formatting when applicable. Reject interactive watermark entries. No original text or image is removed by viewing or validating a redaction annotation. |
| Print production | Check selected and unused printer's mark forms, style labels and the relationship between each colourant name, Separation definition and tint function. Print marks always use the normal slot. Stored [trap networks](pdf-graphics-results.md) retain their additional placement, version, order and appearance rules. |
| 3D and rich media | Check the normal RichMedia appearance, unique settings, shared content, activation assets and instance roles, named configurations, snapshots and view data. Both embedded variants are checked for a declared incompatible type. A linked projection is visible in the active runtime while its measurement nodes are visible. See the [media checks and limitations](pdf-media-results.md). |

`PdfValidationReport.Annotations` contains counts only. The report retains the original page and object references on individual findings. A missing input, exhausted work budget or failed reader operation can stop a scan. Check completion and omitted issues before interpreting the counts. The program and annotation counts have different units. Multiple slots, owners and invocations may share one stream.

## Independent comparison

The inventory checked the SHA-256 digest of every input before matching MuPDF 1.28.2 page and annotation references against the report. For the six files containing appearance programs, pypdf 6.13.2 also independently resolved the full set of stream identities.

| Observation over 6,512 PDFs and 26,924 pages | Count |
|---|---:|
| Annotation entries | 81,662 |
| Links | 76,195 |
| Popups | 2,562 |
| Reply edges with a recorded state change | 1,768 |
| Group members | 323 |
| Rich text representations after group selection | 1,724 |
| Normal slots | 2,930 |
| Rollover slots | 1,096 |
| Down slots | 0 |
| Distinct appearance streams | 1,840 |

All counts agreed. Per-file outcome classifications did not change from the image-validation run. New findings included legacy XHTML missing the required PDF 1.7 identification attributes in four files. One also had two empty style values and a font absent from the default resources. These counts refer to the effective file version even if the document describes a later PDF edition. The largest annotated standard reached the 2,048-detail limit. A missing code in its truncated list cannot establish that the corresponding issue disappeared.

Two additional technical specifications contain five cases where a reviewer sets both a Marked flag and a Review status on the same target. This implementation keeps the histories independent by author and state model. A second change within one history must point to the preceding state. Tests distinguish equivalent Unicode and PDFDocEncoded author strings, different authors, branching transitions and out-of-order references.

The generated comparison used 16 documents with shuffled arrays, two authors per review chain set, nested replies, group members and popups. Direct object lookup in pypdf and MuPDF agreed with FreeSlate on 512 discussions, 5,632 messages, 5,120 replies, 3,072 review changes and 1,024 group members. Separate negative tests covered invalid XML, cycles, cross-page references and a reverse chain of 4,096 comments.

A second pair of documents exercised direct streams and named states in every slot. Eight transformation matrices include translation, non-uniform scale, quarter-turns and reflection. A pypdf-based inverse-coordinate calculation predicted the painted half of each box. The two editions and three display modes selected 384 forms in total. **All 6,144 sampled pixels** matched both the calculation and MuPDF. For the rollover and down reference renders, the selected form was promoted to the normal slot in an in-memory copy, since MuPDF's page raster interface normally displays that slot. FreeSlate used the original document for every mode.

## Limits and reproduction

The discussion API uses the original zero-based annotation indices on a one-based page. It returns stored messages and requires copy permission. It does not evaluate visibility. The view folds replies into the open note and suppresses hidden branches. Long discussions can exceed the physical popup. The display is capped at 65,536 characters of joined text, with four million source bytes budgeted across open notes. The page query has a 32-million-byte text limit and a 500,000-entry limit. Unsupported rich text falls back to Contents. An unknown runtime, private extension, inaccessible external stream or incompatible media asset requires separate handling. Scripts remain inert. The print inventory describes the file before device filtering.

After building PdfCheck, run the focused tests from `tools/PdfCheck` and the comparisons from the repository root. Replace the corpus prefix with a current set of generated, external and specification JSONL reports.

```powershell
python -B -m unittest test_annotation_validation test_annotation_details test_comment_threads test_appearance_iso test_pointer test_media_validation test_media_resources test_artwork test_trap_networks
```

```powershell
python -B tools/PdfCheck/appearance_inventory.py artifacts/pdf/histories
python -B tools/PdfCheck/annotation_compare.py
```

## Legacy shape coordinates

[The paired markup fixtures](../tools/PdfCheck/test_shape_markup.py) render independent polygon, polyline and pen strokes. The two editions select different geometry when a 1.7 coordinate array and a 2.0 path coexist. PDF 1.7 uses the legacy coordinates. The PDF 2.0 rule including EC3 correction 444 requires the legacy array but ignores its geometry when a path is present. If an earlier file contains only a newer path, tolerant display can still draw it while file validation reports the missing array. Repeated polyline endpoints no longer suppress the endpoint decorations. Separate ink strokes remain separate and a one-point stroke produces a round mark.

## Applying redactions

[Redact annotations](../src/FreeSlate/Pdf/Redaction.cs) have a preview and a separate removal operation. Displaying an annotation, printing a page, deleting a note and saving an incremental revision leave the original content available in the source. Never distribute one of those results as a redaction.

The dedicated [copy writer](../src/FreeSlate.Skia/PdfRedaction.cs) starts from the original visible page crop, including its rotation and user unit. It treats each set of four points separately and uses the enclosing rectangle of each set. The fallback is the annotation rectangle. All pending marks count, including hidden ones. Outward rounding and one extra image sample on each edge can cover adjacent material. A slanted mark can remove more than its exact polygon.

The writer allocates new RGB samples. A marked sample never comes from the source image, even through a transparent part of an overlay. A new PDF object tree contains only flattened lossless images of the pages and their drawing instructions. Search text, fields, annotations, links, metadata, thumbnails, attachments, earlier saves, digital signatures and source encryption are discarded. The output is unencrypted. The input file stays intact. The visible page content follows the selected layer configuration.

The default fill is black. With the optional document artwork setting, RO starts at the lower-left of Rect and overrides IC, OverlayText, DA, Repeat and Q. Otherwise the supplied interior colour and formatted label are painted over white paper. This mode is opt-in because replacement content can itself contain confidential data. Review every page of the result for other visible occurrences. The operation has no automatic search for names, duplicates or related details elsewhere. See also the [Adobe overview of hidden information](https://helpx.adobe.com/acrobat/desktop/protect-documents/redact-pdfs/sanitize.html).

The [tests](../tools/PdfCheck/test_redaction_copy.py) inspect the actual decoded image, object dictionaries, stream bytes, extracted text and rendered page through pypdf and PyMuPDF. They cover separate quadrilaterals, multiple marks, all four rotations, a fractional crop, ignored preview artwork, a coloured form with an unpainted remainder, text alignment and repetition. Negative cases include missing marks, incomplete coordinates, unsuitable settings and an existing destination. The operation requires copy and modification rights, native pages, a usable original index, and no active certification or field lock. The 72–600 dpi setting defaults to 144. Resource limits include 40 million pixels per page, a 2 GiB total decoded RGB budget and a 128 MiB compressed image budget.

## Physical placement of print marks

[Print sheets](../src/FreeSlate/Pdf/PrintSheets.cs) assign a physical rectangle in points to each placement. The placement origin and offsets are measured from the top left. The print area and PrintClip of the source follow its page transform. A fixed watermark uses the unscaled portion of the destination sheet as its media reference. It retains its own Matrix, H and V in each tile. A watermark without FixedPrint follows the other page artwork. This API rejects overlap between portions and honours enforced no-scaling.

Use `PdfPrinting.WritePrintSheets` for explicitly arranged native pages. The [tests](../tools/PdfCheck/test_print_sheets.py) read the print preset through pypdf and use MuPDF to measure colour boundaries on two adjacent tiles, three portions of a sheet and scaled ordinary content. Negative cases cover empty sheets, overlaps, placement outside the sheet and forbidden scaling. The desktop print dialog continues to use one page per sheet. For the CLI, pass a one-line JSON array of sheets to `print-copy input.pdf output.pdf --sheets` on standard input.

```json
[{"Width":612,"Height":396,"Placements":[{"Page":1,"Left":0,"Top":0,"Width":306,"Height":396,"Scale":0.5},{"Page":2,"Left":306,"Top":0,"Width":306,"Height":396,"Scale":0.5}]}]
```
