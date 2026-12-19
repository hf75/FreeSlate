# Static PDF copies

FreeSlate implements a new visual document in PDF 1.7 or 2.0. The input is an open PDF with copy permission. This report covers `PdfDocument.WriteStaticCopy` in FreeSlate.Skia, `SkiaScene.Pdf` for imported PDF scenes, the viewer's static export and the PdfCheck commands. Office conversion and PDF/A have separate paths.

## What survives the copy

The default includes all pages in document order. The API also accepts a nonempty sequence of one-based page numbers. Repetitions yield distinct page objects. Each selected page contributes the visible marks and the oriented dimensions after cropping and scaling. FreeSlate checks copy permission including for password and certificate recipients. View changes from forms or layers can affect the output. Local navigation is a separate option and requires **distinct** pages from a single open source.

The default copy is unencrypted, even for an authorized encrypted input. A separate [password-protected output](#password-protected-output) mode uses new credentials. A user who can see this file can access the new drawing programs, images and any visible field contents. Painting over content is unsafe for removal of sensitive data. This mode does not delete hidden drawing instructions securely. Keep the original for editing, text search, tagged reading order, certification, revision history, portfolios and signatures. Text from imported pages is normally drawn as glyph contours. A visible signature appearance does not certify the new document.

## Password-protected output

`WriteProtectedStaticCopy` stages a single visual revision, checks its structure, adds a new Standard security handler and rewrites the object positions and trailer before copying the bytes to the destination. Both staged and protected serializations have a 128 MiB limit. The file identifier, encryption dictionary and cross-reference table stay readable. Strings and streams, including document metadata, are encrypted. The source must permit copying. Owner credentials, user permissions and signatures from the input have no authority over the new file.

| Edition | Security handler | Tests |
| --- | --- | --- |
| 1.7 | R4, AESV2, 128 bits | PDFDocEncoding, length and password checks, object-specific keys, distinct first IDs across exports. |
| 2.0 | R6, AESV3, 256 bits | Stored password preparation, independent validation and key salts, owner binding to U, encrypted permissions, new file key and IDs. |

`tools/PdfCheck/protected_copy_compare.py` generated 96 grant combinations per edition. These combine disabled, limited or full printing with every combination of modification, extraction, comments, filling and assembly. The independent readers were pyHanko 0.38.2, pypdf 6.13.2 and MuPDF 1.28.2. All 192 outputs and 384 owner or user sessions passed. The checks compared the stored permission mask separately from the rights effective in an owner session. All 864 decoded stream comparisons and 480 raster page comparisons with the corresponding ordinary copies matched. The comparison also checked page labels, destinations and outlines.

`test_output_security.py` covers wrong credentials, source refusal, invalid output requests, legacy input revisions, changed permission bits, metadata and local destinations. A later authorized edit preserved both credentials. A user limited to printing could not make that edit. The export path uses no new RC4 content filter. [User permissions rely on reader cooperation](https://qpdf.readthedocs.io/en/stable/encryption.html). These are interoperability and regression tests, without a claim of independent cryptographic certification.

## Certificate-protected output

`WriteRecipientStaticCopy` supports document-level recipients, optional local navigation and new per-group CMS envelopes. The [certificate checks](pdf-encryption-results.md#certificate-copies) cover RSA, elliptic curves, effective operations, unauthorized reads and subsequent revision protection. PDF 1.7 restricted permissions have a known interoperability problem with pyHanko. Prefer PDF 2.0.

## Writer checks

| Clauses in the two editions | Implementation and checks |
|---|---|
| 7.3, 7.5 | Write the requested header and binary comment. Read the backend's single indexed revision using real offsets and object syntax. Keep stream bytes distinct from syntax, including delimiters that happen to occur in payloads. Write a new classic cross-reference table with 20-byte rows. Start the free chain at object zero with generation 65535. Check each row's offset and the entire free chain independently. Verify trailer size, root, startxref and end marker. |
| 7.6, 7.7 | Verify permission before extraction. Walk the new page tree and check parents, counts and ordered leaves. Do not copy encryption, signatures, source actions, embedded files or orphaned parent-tree entries. Rebuild local navigation only by explicit request. |
| 7.9, 14.3 | Use the caller's new properties only. Store UTF-16BE with a byte order mark where needed in 1.7. Use a UTF-8 XMP stream with a PDF 2.0 catalog reference and no Info dictionary. Serialize language alternatives, ordered creators and simple values with their own RDF syntax. Preserve carriage returns, line feeds and XML-sensitive characters. Reject undefined controls. Interpret unspecified timestamps as UTC and normalize local times to UTC to whole seconds. A supplied UTC time must not acquire the host's local offset. |
| 7.10, 8.7 | Share equal shading functions by content after a digest and byte comparison, keeping all pattern coordinates, masks and clipping local. For a continuous uniform set of linear segments use a sampled function only if the nodes are exactly representable. Store 16-bit samples in channel order with a matching Decode and Range. For long nonuniform stitching functions divide the intervals into balanced children, retaining the original bounds, encodes and discontinuities. |
| 8.3, 11.6, 14.11 | Apply the same user-unit scaling to paper and marks. Preserve the upper left corner after rounding the backend canvas outward. Use decimal notation for very small positive extents. Verify image opacity in a masked raster. For new static copies the default backend grid has four device units per point (288 dpi), which avoids an inexact transform at the centre of radial gradients. The page remains vector-based. |
| 14.4 | Create a fresh pair of equal file identifiers from the new object bytes and random data. Re-exporting the same input produces an independent identifier. |

The default renderer consumes one page scene at a time, retaining page geometry for the final walk. It still buffers the backend PDF and final file in memory. Font and document caches are shared across pages. This limits the size of one export. The source must have a supported presentation and available resources. Missing or substituted fonts, damaged documents, unsupported media and device-specific effects can change appearance. The export path does not repair such differences.

## Independent comparisons

The checks in [static_compare.py](../tools/PdfCheck/static_compare.py) bind the input to an existing SHA-256 manifest. PdfCheck rechecks each opened file against that digest. The independent pass checks headers, startxref, every cross-reference entry, the trailer and file identifiers before opening the copy with pypdf in strict mode and MuPDF. It compares all dimensions and the raster hashes of the two editions. With `--source-raster` it also compares original and exported RGB pages with MuPDF. Input rendering warnings are separate from output warnings. The reports retain aggregate values and page indexes, without document text, identifiers or rasters. Temporary exports are local and removed after inspection.

The original writer hit its function processing budget on nine one-page files. Long stitching functions also caused MuPDF diagnostics. With the new writer all 24 copies from a focused twelve-file set passed on 122 output pages. The two versions together used 35,319,266 bytes. All 6,380 cross-reference rows checked out. For these 61 original pages at 60 dpi the mean absolute deviation was 1.2203 out of 255 per channel across 21,070,026 pixels. The largest page mean was below 3.8382. No size difference exceeded 0.02 pt.

[static_gradient_compare.py](../tools/PdfCheck/static_gradient_compare.py) exercises linear, square, square-root and discontinuous functions, axial and radial geometry and both editions. An independent pypdf reader evaluates all resulting function graphs at 4,097 inputs each, including endpoints. Across 65,552 evaluations the maximum absolute difference from the analytic target was 0.606 or less on the 0–255 scale. For 3,932,160 pixels per reader at 72 and 144 dpi, every RGB channel of the copy was within one value of the original in MuPDF 1.28.2 and independently in Poppler 26.11.0. The comparison fails if that bound is exceeded. Earlier a shift of about 0.00000763 pt led to ten pixels outside a four-value tolerance in MuPDF. The test covers the default grid. A caller-specified raster grid can affect boundary samples.

## Stream and viewer behaviour

An invalid index, duplicate navigation page, unrelated document, cancellation during preparation, malformed property or unsupported edition fails before writing to the destination. A non-seekable output stream must be at its beginning. The caller owns the stream. A transport failure during the final commit can leave a partial stream. The PdfCheck command creates a new file only. The viewer holds the original open, rejects the source path, writes to a new temporary file beside the requested destination and flushes before publication. In a headless Avalonia session, six focused checks included an interrupted write, replacement of a separate target, two unequal rotated pages, a bookmark, twelve local links, and reopening the new PDF in the application. The operating system picker was outside the checks.

## Image cells

A two-pixel image on a 0.96 pt grid exposed a colour change after export. An intermediate raster changed the cell period. Opposite reflections in the backend's grid and cell also changed the edge selected by MuPDF when fitting the repeats. A whole, unclipped image tile now uses the source grid directly. The writer composes the cell transform into the pattern matrix and rounds the recomposed origin once at the backend precision. It checks the complete cell program before doing so. A cell with additional marks or gaps keeps its own bounding box and paint operations.

For three affected pages, source and output were identical in MuPDF at 36, 72, 144 and 216 dpi with a 1,024 pixel long-edge cap. This comparison included 5,030,972 pixels across the four runs. Further fixtures cover nonzero bounding box origins, quarter turns, horizontal, vertical and double reflections, cells with a painted overlay, unequal steps and clips. The [test suite](../tools/PdfCheck/test_static_patterns.py) checks stored image bytes as well as positions and colours.

## Full collection

The final comparison used 6,512 input hashes, 26,924 source pages and 7,601 selections of up to 16 pages. The Adobe 1.7 reference had no copy permission. Its 756 pages accounted for 48 separate refusals and no output. A source may therefore contribute many selections. This is a page-by-page test across the collection. It does not imply that the largest documents can be written as single files within the memory limits.

| Check | Result |
|---|---:|
| Authorized pages tested once per edition | 26,168 |
| Files produced, PDF 1.7 and 2.0 together | 15,106 |
| Output pages checked | 52,336 |
| Bytes written to temporary files | 9,451,181,672 |
| Cross-reference rows checked | 311,338 |
| Indexed objects examined | 296,232 |
| Incomplete output checks, file violations or independent audit failures | 0 |
| Different raster hashes between the two editions | 0 |
| Largest page dimension error | 0.0000391 pt |

### Original against copy

MuPDF rendered the original and the corresponding visual copy at 36 dpi, with a 1,024 pixel long-edge limit. Over 3,155,831,280 pixels, the pixel-weighted mean absolute channel error was 0.97544 on a 0–255 scale. 71,615,378 pixels (2.27%) differed by more than 16 in at least one channel. The median page mean was 0.82142 or lower, the 95th percentile 2.52961 or lower and the 99th percentile 3.65812 or lower. There were 600 exactly identical pages. No page exceeded the 0.02 pt size tolerance or triggered the loss or addition of a whole page of visible ink. These tests cannot exclude missing individual marks or changes to text or colour.

The two largest page means were on PDF pages 810 and 21 of the EC3 edition. Open annotation notes are painted in FreeSlate's View state. MuPDF omits the popup windows from the page raster. A separate export of these pages after closing the notes reduced the mean on page 810 from 9.67212 to 2.54699 and on page 21 from 6.49025 to 1.49473. Both pages are included **with** their original open state in the aggregate above. Before exporting, callers can change the note state with `SetAnnotationNote`. Using the Export layer configuration can also change the visible layer set.

To repeat the full test, first follow the [corpus instructions](pdf-conformance.md) to create the three JSONL manifests with the same prefix. Then run the following command at the project root, substituting the manifest prefix if needed.

```powershell
python -B tools/PdfCheck/static_compare.py --prefix artifacts/pdf/cells --out artifacts/pdf/static-repeat.jsonl --pages 16 --dpi 36 --source-raster --workers 2
```
