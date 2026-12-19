# PDF file references and associated graphics

## Scope and reproducibility

The reader exposes two complementary inventories. ISO 32000-1 clause 7.11.7 maintenance starts with the active indirect index. Typed entries may be disconnected. The use-site inventory follows the catalog and page graph through defined file specification positions, including untyped dictionaries, inline values and simple strings. A private key by itself gives an untyped action no file semantics. A second path through an extension cannot hide a standard position. Resource name maps accept arbitrary names.

`FileReferenceHistory` inspects saved prefixes in order using the corresponding trailer, xref and permissions. Missing revision boundaries, wrong credentials and resource limits fail explicitly. The limits are 128 saves and 512 MiB of cumulative prefix lengths, with separate bounds on object visits and returned bytes. No file is opened using a value from a PDF. The original source and its previous saves stay unchanged.

The path APIs keep the byte components separate from the Unicode display name. Legacy platform parsing treats separators as single-byte delimiters. Callers with encoding knowledge can supply complete components for multibyte names. Relative URL resolution uses the spelling rules of the selected edition. See [RFC 1738](https://www.rfc-editor.org/rfc/rfc1738), [RFC 1808](https://www.rfc-editor.org/rfc/rfc1808) and [RFC 3986](https://www.rfc-editor.org/rfc/rfc3986). An empty reference, excessive parent steps and the escaping of tilde distinguish these rules. File references with an embedded scheme, authority, parameters, query or fragment are rejected in this relative path operation. Resolved strings grant no access.

## Associated files in PDF 2.0

For 14.13.5, the engine distinguishes a resource definition from each actual AF sequence using a named property list. The relationship and array tests follow the [approved corrections for clause 14](https://pdf-issues.pdfa.org/32000-2-2020/clause14.html), including issues 374 and 568. The reader also reports associations with the catalog, pages, annotation dictionaries, XObjects, structure, metadata and document parts. An external-only association has no locally extractable payload.

`MarkedProperties(page)` records lexical position even for hidden content and alternate annotation appearances. Stream offsets count decoded bytes starting at zero. Program offsets include the line feed inserted between page content streams. The invocation chain distinguishes a repeated form, glyph string element and byte, a mask or pattern and a particular appearance state. Inline samples are skipped by the image parser. Unterminated spans create no completed range. The scan limits work, program size, recursion depth and stored positions.

`MarkedScene(page,index)` isolates the marks executed inside one range. The optional Skia `PdfMarkedCoverage.Measure` API returns its raster alpha on transparent paper and the smallest enclosing pixel rectangle in displayed points. Other paints do not obscure the selection. This viewer aid has the resolution of the requested raster and is independent of the exact source offsets. Transparent, clipped and non-painting sequences can have no covered pixels. The one-based page number and zero-based property index refer to the current document. Raster dimensions, area and density are bounded. Copy permission is required for these exports.

## Verification on 18 December 2026

* 101 focused checks passed for the file and property APIs, diagnostics, metadata, revisions and layer traversal. Cases include malformed URLs, historical DOS and Mac syntax, escaped bytes, encrypted history, shared resources, clipping, transparent masks, tile reuse, alternate appearances, repeated forms and Type 3 glyphs.
* [Source comparison](../tools/PdfCheck/association_compare.py) with pypdf 6.13.2 and PyMuPDF 1.28.2 matched all 272 ranges, 816 byte positions and ten historical saves across 48 generated documents. [Attachment comparison](../tools/PdfCheck/attachment_compare.py) matched both embedded payloads in the local PDF Declarations reference file.
* [Coverage comparison](../tools/PdfCheck/coverage_compare.py) used separate single-object reference pages rendered by PyMuPDF at 72, 144 and 216 dpi, four page rotations and two user unit scales. All 96 alpha planes matched byte for byte, including 1,686,720 opaque pixels among 12,096,000 samples. These are geometric, integer-aligned fixtures.
* The 6,512-file comparison against the metadata build had identical outcomes and diagnostic counts. No previously completed file became incomplete and no page count decreased. See the [regression record](pdf-conformance.md) for the combined run.

## Record and section associations

`PdfDocument.DocumentPartPath(page)` returns the ordered path to a page owner. The metadata for the batch, record and section remain separate. `PagesForDocumentParts(objectNumbers)` expands nonempty subtrees in the order supplied by a caller, preserving repeated selections. The grouping depends on a valid, nonoverlapping partition. A nonexistent object number or an inconsistent hierarchy cannot be used to select production pages.

`PdfCheck part-pages document.pdf 2` shows the path for page 2, the pages belonging to its record and associated files along that path. An optional third argument such as `10,9,10` replaces the record selection by an explicit order of part object numbers. File associations retain their defining owner even when the owner is a non-leaf node.

`test_part_selection.py` combines three levels, four pages and two records with separate file references. It also checks the three situations in 14.13.10 with independent local data. The example for a graphics sequence uses the MCAF entry in a property list dictionary required by the corrected 14.13.5 and table 409a (EC3 issue 374). A bare array at the Properties entry triggers a validation error. No job ticket or stored data file is executed.

## Paths, volatile inputs and wrapper names

`test_file_spellings.py` exercises both generic path spellings, empty names and named file systems. The URL checks distinguish [RFC 1738 section 2.2](https://www.rfc-editor.org/rfc/rfc1738#section-2.2) and the component grammar of [RFC 3986 Appendix A](https://www.rfc-editor.org/rfc/rfc3986#appendix-A). Relative paths use the edition's traversal and escaping rules, including [RFC 1808 section 5.2](https://www.rfc-editor.org/rfc/rfc1808#section-5.2). This checks syntax without determining reachability, registration or protocol-specific resource semantics. Advice on legacy case collisions, short names and suffixes compares names in the same byte directory, within 4 MiB and 65,536 comparisons. Diagnostics omit the supplied names.

`test_volatile_inputs.py` supplies alternate page programs as local byte arrays and checks the provider count and a pixel in every rendered output. With V true the byte supplier runs again on each decoding. The tests put V on either level of an embedded carrier and check unrelated identities. No document path is supplied to the callback. Fixed input bytes are immutable snapshots.

`test_file_maintenance.py` queries unembedded, typed indirect specifications. The query checks extraction rights and uses the active cross-reference entries. Matches compare the decoded PDF string bytes without converting between encodings or file systems. Inline strings can be discovered only at known positions. Candidates are never linked automatically.

`test_payload_names.py` checks the public generic name separately from the Unicode alias. Automatic F names may identify Standard or Adobe.PubSec when this does not repeat the private source name. A custom handler name never becomes an inferred file name. Only a source supplied as a named file stream permits comparison with a known file name. The caller must keep both aliases independent of personal or sensitive names.
