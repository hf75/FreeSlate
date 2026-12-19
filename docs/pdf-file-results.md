# PDF object, tree and revision checks

Measurements on 18 December 2026 cover the diagnostic reader for ISO 32000-1:2008 and ISO 32000-2:2020 with EC3. The [requirement register](../catalog/format/pdf/requirements.tsv) links each check to its clause and executable examples.

See [protection checks](pdf-encryption-results.md) for handler declarations, stream access, editions, related attachments and wrapper files.

## What is checked

| Area | Reader behavior |
|---|---|
| 7.2–7.5 | Compare parsed object and section intervals with the intervening bytes. Strings, comments and embedded data can contain apparent object and EOF markers. Report hidden tokens, overlaps, unindexed definitions and unrecognized bytes at their physical offsets. Each compressed object has its own end position, even when two numbers are adjacent in an object stream. |
| 7.3.8 | Check stream lengths, EOLs, parameter alignment, external file specification types and optional decoded length hints. Never open external data during validation. An uninspected stream makes the report incomplete. |
| 7.5.4–7.5.8 | Check conventional rows, stream fields, free lists, generations, object stream membership and supplemental indexes. Object zero heads the free list. A compatibility pointer can expose stored objects behind free placeholders. A normal update preserves a replacement's generation, advances it once on deletion and cannot reuse a retired number. |
| 7.7 | Verify catalog and page value types in context. Check parents, children, counts, inheritance, local attributes for linearization, optional content properties, page dates, navigation order and the destination types of the standard name trees. |
| 7.9 and 14.4 | Order keys by unsigned bytes or integer value, compare subtree bounds, keep byte strings separate from text and compare permanent identifiers using resolved bytes. The two PDF 2.0 identifiers can be longer than sixteen bytes. |

The controls include EC3 changes for indirect references in catalog and trailer dictionaries, required structure and document part root references, non-empty page trees and the UTF-16BE keys of the rendition tree. A page or metadata edit can make a direct PDF 2.0 Info dictionary indirect in the appended section. Both operations preserve the previous byte prefix and permanent file ID.

## History and limits

`PdfDocument.Validate` checks earlier prefixes in chronological order using their own index, effective version, object identifiers, page tree and lookup dictionaries. `HistoricalFiles` records object counts, byte lengths and findings for each earlier save. A physical structure failure in an earlier prefix gives the active report a `PriorFileSyntax` finding. A superseded page or lookup tree can have its own findings without changing the semantics of the current view. An unsuccessful page layout no longer prevents independent object and tree checks.

Historical structural inspection does not paint old pages. For a full check of the effective content at one verified boundary, use `ValidateRevision`. Calling it does not recursively recheck all preceding prefixes. A recovered index supplies no invented history. The parser bounds section traversal, nesting and object counts. Additional history work has cumulative budgets of 128 MiB of source prefixes, two million indexed entries and 512 MiB of charged decoding. At most 2,048 historical findings are retained in addition to the active report's 2,048. Unverifiable boundaries, missing credentials, unsupported encodings, processing limits and truncated findings prevent a complete result.

## Measurements

The [independent comparison](../tools/PdfCheck/file_syntax_compare.py) used pypdf 6.13.2 and PyMuPDF 1.28.2. It built sixteen files in each of three families across both editions. The conventional family replaces, releases and reuses an identifier. The stream family stores page dimensions as two compressed members. The hybrid family uses a supplemental stream followed by another conventional update.

| Measurement | Result |
|---|---:|
| Synthetic files with matching hashes, save counts and outcomes | 48 of 48 |
| Exact prefixes opened independently and checked for dimensions, streams and colour | 192 of 192 |
| Active object counts across those prefixes | 1,120 objects |
| Direct positions checked against the physical headers returned by pypdf | 1,040 |
| Compressed lookup entries inspected by pypdf | 128 |
| Single-section classic tables checked independently by fixed-width byte reads | 3,283 |
| In-use object offsets in those classic tables | 1,173,093 |
| Page dictionaries with PieceInfo and no LastModified confirmed by MuPDF | 84 in three files |

pypdf issued 224 warnings about subsections beginning at a nonzero object. The updates contain only the changed rows. Each reported positive offset also had to point at the expected object number and generation in the original bytes. The pypdf entry totals include earlier generations retained in its lookup tables. MuPDF reported no repairs in the synthetic set.

The 6,512-file comparison preserved all outcomes, examined page counts and 6,491 complete runs. Three files gained the page date finding. Eight had earlier structural errors, covering seven invalid object-zero entries, one subsection header and one missing range over nine historical saves. An initial detector counted re-exposed supplemental rows in 3,211 files and repeated object zero in one further file. Checking the location of the supplemental stream and the role of the free-list head removed those false positives. A control still rejects a conventional unchanged or rewound definition.

Run the [object and history fixtures](../tools/PdfCheck/test_file_syntax.py) and [page tree fixtures](../tools/PdfCheck/test_page_structure.py) with the main regression suite. After generating the three validation files with a common prefix, the independent check can include the corpus. Omit the final option for synthetic inputs only.

```powershell
python -B tools/PdfCheck/file_syntax_compare.py --out artifacts/pdf/tree-syntax-compare.json --corpus artifacts/pdf/tree
```

These measurements cover the stated diagnostic scope. Other payloads, page operators, dynamic form behavior, external files and trust decisions have their own checks and limits.

## Linearized layout and range access

The [layout tests](../tools/PdfCheck/test_linear_layout.py) build three-page files with the second logical page at the front. Both placements on either side of the opening page work. PDF 2.0 also permits a hint stream before the catalog. The optional intermediate startxref and EOF do not determine the revision boundary. A stale L disables accelerated access. The validator uses parsed object intervals and index records to check parameter types, offsets, numbering, generation, indirect Length placement, document and page groups, shared dependencies and required table positions. It reports incoming references to the parameter dictionary or a hint stream. The original paper examples do not serve as literal byte offsets.

The [session API](../src/FreeSlate/Pdf/LinearSession.cs) accepts an immutable seekable input. It leaves network authorization and transport to the caller. Plan reports uncached ranges from the hints, including the relevant 20-byte rows of a conventional main table. Cross-reference streams are decoded in full. Additional dependencies may require further reads. Stale length or unsupported hints request a full open. The caller must reopen if the source changes, including replacements that keep the same length. The cache and all reads remain subject to the reader's memory and request limits.

[Navigation and drawing](../tools/PdfCheck/test_linear_session.py) exercise local destinations and both directions along an article, interrupted reads, cancellation, input offsets, short and split hints, and repeated page visits. On a 229,509-byte test file the reader exposed a link and article target at 1,664 bytes. It painted the first two provisional frames at 1,741 and 1,848 bytes before loading the 150,000-byte image payload. A later visit to the cached page required zero further input. Intermediate frames can omit objects. The final pass paints the original program in order.

[The independent comparison](../tools/PdfCheck/linear_compare.py) used pikepdf 10.18.5 with libqpdf 12.4.2 and PyMuPDF 1.28.2. The matrix covered 64 qpdf outputs across four page counts, two editions, two index forms, compression on and off, and both shared and unshared resources. Ten locally generated controls exercised both ways of encoding hint lengths and all permitted primary stream placements. All 74 passed the qpdf linearization check with logical page 1 first. All 360 session results matched the reference RGB bytes, with one revision and disjoint underlying byte reads. With page 2 first, qpdf's checker disagreed about the initial page object. The separate tests compare those cases to the actual catalog destination, page order, and rendered reference.

The strict checks recorded these differences from the qpdf file layout. All 64 outputs numbered the primary hint stream before the page objects. All 32 PDF 1.7 outputs included ID in the main trailer. All 32 cross-reference stream variants placed T on the byte before the stream, used generation zero for the free object-zero entry and stored the page tree root in an early object stream. The reader can still open these files. The T tolerance for a one-page file requires a matching Prev and a stream immediately after the opening section. The 10 control files had no reported violations. No live server timing or delivery guarantees follow from the stream probes.

A [linearized outline control](../tools/PdfCheck/test_linear_session.py) puts the opening outline in the first-page group and the structure target of an SE entry in the later logical structure section. Checking the outline hierarchy independently prevents a link to one heading from counting the entire structure tree as a page dependency. The opposite control still reports a first-page form in the wrong section. The 6,512-file comparison retained all 6,491 complete inspections and did not lose any pages.

## Comparing stored objects

[Structural comparisons](../src/FreeSlate/Pdf/ObjectComparison.cs) use 8.8 and Annex J of ISO 32000-2. `CompareObjects` compares live object numbers in any two open, copy-authorized documents. `CompareXObjects` additionally checks for image or form streams. PdfCheck accepts a JSON array of number pairs on standard input.

```sh
echo "[[5,7],[9,9]]" | dotnet run --project tools/PdfCheck -- compare-objects left.pdf right.pdf --xobjects
```

The reader resolves indirect storage independently on each side. Numeric comparison keeps integer tokens exact beyond the range of consecutive binary64 integers. A mixed pair uses the real representation. String comparison works on recovered bytes without text conversion. Names retain case. Array order matters. Dictionary order and null-valued dictionary entries do not. An iterative comparison records pairs of nodes to terminate cycles while checking multiple distinct targets of a shared node.

The stream result separates decoded byte equality from complete dictionary equality. Two different encodings with identical decoded bytes can still have different Length or Filter entries. Other metadata can distinguish the objects too. [Test cases](../tools/PdfCheck/test_object_comparison.py) include byte-distinct XObjects with matching pictures, compression cascades, cyclic graphs with a mismatching branch and comparisons across 2,001 nested dictionaries. Unsupported filters and exceeded work budgets fail the operation.

## Lexical forms and references in 7.2 and 7.3

* [Lexical cases](../tools/PdfCheck/test_lexical_edges.py) exercise octal truncation, escapes followed by digits, arbitrary bytes, empty strings, decoded name lengths and non-equivalent UTF-8 byte sequences. The decimal EBNF diagrams and the object and generation diagrams are on the local EC3 supplement pages 1004 and 1020. The grammar for ordinary integers still allows signs and padding. For object identifiers the diagnostic applies the stricter EC3 spelling after resolving any catalog upgrade. Older 1.x input receives portability advice when these spellings occur. The fixed-width cross-reference rows use their own grammar.
* A loose object can contain a reference. Lookups follow the chain iteratively and cache the result, including a missing target. Synthetic tests include 4,096 links, an upgrade through the catalog, self and longer cycles, and a compressed member with a reference as its entire body. A separate limit of 65,536 links bounds a lookup, in addition to the nested object read budget. Linearization checks and revision planning use the stored reference edges. Removing an annotation leaves a slot in use if a stored alias still points to it.
* [Typed values](../src/FreeSlate/Pdf/PdfValues.cs) retain lexical real identity for integral real values and exact large integer values where binary64 alone would round. The retained metadata follows boxed operands through foreign template imports. The test reopens the emitted property list in pypdf and checks the type and value of each number. Real arithmetic continues to use binary64.
* [Display names](../src/FreeSlate/Pdf/NameText.cs) decode valid UTF-8 after PDF name unescaping. A malformed sequence retains its byte-preserving representation. [Examples](../tools/PdfCheck/test_name_labels.py) cover font family selection, mapping a custom structure role to a standard type and two differently encoded spellings of a spot ink. A plate's ColorantLabel is for display. Keep the original Colorant for lookup.

## Dictionary entries and stream boundaries

[Dictionary examples](../tools/PdfCheck/test_dictionary_entries.py) check direct name keys, escaped duplicates, object references in values, effective nulls and private type identifiers. A key named Type in a resource directory can be an ordinary resource name. Its referenced state dictionary has its own type requirements. The processing limit of 65,536 parsed pairs counts null entries before removing them. The 65,537th pair reports an incomplete examination.

[Stream examples](../tools/PdfCheck/test_stream_envelope.py) include binary payloads beginning and ending with line breaks, a local placeholder next to an external file specification and illegal placement in a direct value. Repeated filters still run in array order. In PDF 2.0 the advice on repeated stages applies to each of Filter and FFilter separately. The [filter measurements](pdf-pipeline-results.md) cover writing and independently reading filtered bytes.

## Enclosing streams and cross-reference offsets

For PDF 2.0, the offset origin is the percent sign of the header. The [header reader](../src/FreeSlate/Pdf/PdfHeader.cs) uses the final directory offset to disambiguate possible header markers. The [enclosure tests](../tools/PdfCheck/test_pdf_origin.py) cover a false marker, an apparent decimal operand at an absolute offset, binary preambles, a catalog upgrade, signatures, both directory representations and byte-exact historical extraction. Existing 1.x files with preceding data remain readable with a header diagnosis. An enclosing file with absolute offsets is also readable if its table can be identified. Neither invalid representation is eligible for a new revision. For unverified data or an ambiguous file the reader may still require recovery.

The [address checks](../tools/PdfCheck/test_pdf_addressing.py) require exact row boundaries, permit reordered update runs, identify duplicate entries and suppress otherwise visible objects numbered above trailer Size. Equality already violates the expected size calculation. Table 15 specifies the missing-object behaviour for numbers strictly greater than Size. In an incremental chain an ignored address also hides the previous definition. The tests compare the rendered page, information dictionary and indexed history. The linearized session checks include markers crossing an input buffer boundary, a caller-supplied starting position, repeated page access and non-overlapping physical reads. The range preview falls back to an ordinary open when the initial scan exceeds the reader budget or cannot identify the parameter dictionary.

[Line-boundary tests](../tools/PdfCheck/test_token_lines.py) build both editions using CR, LF and CRLF throughout, with LF or CRLF immediately before stream data. A classic cross-reference keyword sharing a line with an object now produces `XrefLine` at the keyword. Horizontal indentation, separate comments and occurrences in stream data are distinguished from this error, including for earlier revisions.

The [trailer cases](../tools/PdfCheck/test_pdf_trailer.py) cover line endings and previous-section lookup. For classic PDF 1.7 tables the reader understands the indirect Prev described by Table 15 when the target is a locally indexed integer, including a member of an authenticated object stream in a hybrid save. The [lookup and writing controls](pdf-annex-review.md#indirect-previous-section-offsets) exercise both spellings. Writers default to the direct spelling used in worked examples. PDF 2.0 requires direct offsets. A cross-reference stream also needs direct index fields. The specific PDF 2.0 permission in 7.5.5 for second-class trailer names takes precedence over the general caution in E.1. The reader logs a portability advisory and still rejects private third-class names. The [PDF Association corrections](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html) distinguish the start of an index stream from the xref keyword.

Two exceptions to generic discriminator checks are exercised separately. Only UseCMap among the CMap-specific dictionary entries affects ToUnicode under 9.10.3. Mac OS embedded-file parameters in PDF 1.7 use an integer Subtype code under Table 47. The attachment checker still verifies its four-byte form.

## Object streams and paired directories in 7.5.7 and 7.5.8

The [directory examples](../tools/PdfCheck/test_stream_directory.py) include reversed object numbers, adjacent values, zero-width default fields, wide unsigned fields with leading zeros, invalid high bytes, duplicate ranges, partial entries and the direct-value rules for each edition. The reader can locate the end of a PDF 1.7 index before resolving its indirect Length. It checks the stored length on the ordinary indexed read. A PDF 2.0 catalog upgrade also activates the stricter common-field rules of issue 246. An integer outside the supported address range cannot wrap to an apparently valid object. An absent member index has no defined default for type 2.

[Linearized examples](../tools/PdfCheck/test_linear_directories.py) have a binary first-page index and a binary main index in a single save. Tests compare previews of both pages with MuPDF and independently place the catalog, parameters or a page inside a compressed slot to check the required exclusions. The validation path checks the public addresses of the encryption dictionary and, for PDF 2.0, the encrypted catalog before authentication where the header already supplies the edition. An upgrade in the catalog is checked once the catalog is accessible.

For PDF 1.7, a [hybrid file](../tools/PdfCheck/test_hybrid_visibility.py) has a second set of addresses available to a classic reader. Validation follows visible arrays, direct dictionaries, required links identified from the local schema and selected additional links for pages, outlines and resources. A hidden optional reference can legitimately disappear. A visible array element cannot. The check covers 924 unconditional required-entry flags in the generated model. Conditional rules that need the interpretation of a particular feature still depend on that feature's checks. A separate earlier definition is examined at its own revision boundary. This is a structural check and does not emulate a particular pre-1.5 viewer.

## Document catalog and page tree

[Page depth checks](../tools/PdfCheck/test_page_depth.py) use both editions, a three-page tree with 4,096 nested branches, an indirect last Kids array, rotated and cropped content, a form resource and ordinary sibling pages. The checks verify 4,106 indexed objects, three examined pages, colours and output sizes of 120 by 90, 72 by 100 and 120 by 90 pixels at 72 dpi. They also report a false count of two billion and an invalid annotation at its actual page and object, exercise repeated ancestors and pages, and distinguish the corrected PDF 2.0 child and count constraints of issue 271.

The [tree reader](../src/FreeSlate/Pdf/PageTree.cs) keeps an explicit path of child cursors. It permits up to 250,000 distinct nodes and one million visits. These are local work limits. It uses no declared count for allocation or stopping. The same ordered sequence of stored leaves feeds annotation, form, navigation and edition checks even if a separate XFA layout is displayed. The checks for signed page containers also use the iterative walk.

Only Resources, MediaBox, CropBox and Rotate are inherited. A missing page program renders blank but still requires Resources. The validator rejects empty content arrays, direct annotations and invalid template links. [Page sources](../tools/PdfCheck/test_page_sources.py) verify that an invisible template needs its own resources and media extent and never consumes a visible page index. Aliases do not repeat diagnostics. [Language checks](../tools/PdfCheck/test_catalog_language.py) cover missing, null, empty, ill-typed, invalid and UTF-16BE catalog declarations and the scope of element and span overrides. An XMP description can supply descriptive metadata without guessing the language for speech.

## Content programs and resources

The [program checks](../tools/PdfCheck/test_content_contract.py) run all 24 nesting orders of graphics state, marked content, compatibility and text with both BMC and BDC in both editions. Every well-formed sequence ends with a visible red rectangle. Crossing two pairs in each of the six possible combinations triggers the corrected PDF 2.0 rule of issue 302. The older edition has its own marked-content restriction. A private operator consumes its own operands within BX and EX, while a reference inside an array inside a dictionary remains illegal. A literal string spelling a reference is ordinary data.

[Resource checks](../tools/PdfCheck/test_resource_sets.py) distinguish local names in nested forms, implicit default colour spaces, inline image selections, aliases, category collisions and null entries. The validator checks the shape of Properties even in unpainted page templates. For PDF 2.0, [page advice](../src/FreeSlate/Pdf/PageResourceUse.cs) compares explicit selections in each fully examined page program with its declared resource set and with the first such use of the same dictionary. Implicit defaults and ProcSet are excluded. The scan limits its accounting to a million work units across the document. Unrecognized private instructions can have additional semantics, so a suggestion to review a resource never causes removal or automatic merging.

## Name and number trees

The [lookup tests](../tools/PdfCheck/test_lookup_depth.py) use 4,104 objects including two branches of 2,048 edges each. They inspect a page label and raw destination names, follow the rebuilt indirect values, and verify an incorrect intermediate bound at its actual object. A second set covers repeated nodes, cycles, direct and indirect null keys, conflicting pair fields, and adjacent signed integers outside the exact range of binary64. Validation compares integer keys by the original integer value and byte-string keys by unsigned bytes.

[LookupNodes](../src/FreeSlate/Pdf/LookupNodes.cs) uses a cursor per active ancestor. It visits up to 250,000 distinct nodes and one million child positions including the root. Pair examination has its own one-million limit in the general reader and validator. Individual consumers retain smaller limits on scripts, names, item counts or bytes. The sparse reader can prune a subtree by its bounds. Validation visits all children to check those same bounds.
