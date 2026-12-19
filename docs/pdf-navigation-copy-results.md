# Static copies with local PDF navigation

## Contract

Use `PdfDocument.WriteStaticCopy(destination, version, pages, includeLocalNavigation: true)` to retain local navigation in a new visual PDF 1.7 or PDF 2.0 document. The application has a separate option for each edition. Navigation is off by default. Page numbers are one-based at the API boundary. Each selected page must occur once, belong to the same open document and match its source geometry. For scene-based export the writer also checks the origin token and the canvas page number. A foreign page from an equally sized document fails before publication.

This path has the same permission, confidentiality and flattening properties as [static export](pdf-static-results.md). A bookmarked document can disclose its original titles, names, page labels, destinations and visible fields. Keep the source if forms, media, scripts, review comments, signatures, logical structure or interactive appearance changes are needed. Opening the new copy runs no original actions.

## Selection and interaction decisions

| Input | Treatment |
|---|---|
| Page tree and content | Allocate new pages and map the original page numbers to their new references. Keep the oriented crop and any output user unit. The selected display state determines the artwork. |
| Explicit local target | Require an owned page, a known mode, the correct number of operands and valid numbers or permitted nulls. Drop empty rectangles, negative zoom, unresolved references and omitted pages. Keep the current-axis convention of nulls. Preserve zero zoom. |
| GoTo and direct destinations | Resolve either a single direct destination or a supported action. Skip ambiguous entries with both. Store only an explicit destination. Drop follow-up actions even for an accepted primary destination. |
| Name dictionaries and byte string trees | Keep separate key spaces even when the displayed names are identical. Rebuild only selected unambiguous definitions. Sort string keys by the original bytes. Write exact child limits and omit root limits. Do not copy other name trees. |
| PDF 2.0 structure destination | Resolve membership in the structure tree and use the destination's content page. Fall back to the ordinary destination for an unusable structure target. A valid preferred target on an omitted page is dropped. Keep no structure pointer in the copy. |
| Named page step and document part | Resolve FirstPage, LastPage, NextPage and PrevPage in the original document. Use the owning link page for relative steps. A reachable PDF 2.0 part can target its start page. Then apply the inclusion map. |
| Unsupported interactions | Drop remote and embedded jumps, URIs, launch, file specifications, script, submission, multimedia, thread and other actions. Omit catalog startup actions, events, document parts, form fields and non-link annotations. |
| Outline | Retain sibling order, grouping headings with retained descendants, text, colour and emphasis. Derive new parent, sibling, first and last references. Recompute the signed visible counts after pruning. Discard empty headings with no retained destination. |
| Page labels | Build a new number tree with zero-based range starts. Preserve prefixes, numbering styles, blank display labels and offsets at discontinuities. Adjacent selected pages sharing an original range may share an output range. A source without a label tree gets no tree. |
| Link | Check active layers, annotation flags and optional owning page. Skip foreign, hidden or zero-area links. Leave the original visible appearance in the page drawing and create a borderless link owned by the new page. Apply no-rotation and no-zoom anchoring before transforming the annotation geometry. |
| Link area | Keep simple counterclockwise quadrilaterals, including concave ones. Normalize clockwise and common Z order. Use the rectangle if a point is outside it, nonnumeric or degenerate, or the array has incomplete groups. The viewer, vector link regions and writer share the same ordering routine. |

### Geometry

The transformation composes the input sheet's crop, user unit and right-angle rotation with the conversion from displayed points to the output user space. This includes any upper edge padding from the backend grid. The new sheet is unrotated. XYZ keeps its zoom. Fit and FitB need no coordinates. FitH and FitV exchange roles after 90° and 270°, as do FitBH and FitBV. The coordinate follows its original axis. FitR uses the extrema after transformation. Every link vertex follows its own **source** sheet while every view operand follows its **target** sheet.

Limits on the navigation graph include 96 outline levels, 250,000 new navigation objects, a 32 MiB construction budget and the writer's file and object bounds. Very long legacy names or keys that cannot be represented in the requested edition can be omitted from the directory. Resolved links still use explicit destinations. Broken, duplicate and cyclic source structures are unsuitable for faithful editing.

## Independent tests

[The coordinate comparison](../tools/PdfCheck/navigation_copy_compare.py) builds originals for both editions, with four differently rotated pages per file. It crosses all source and target rotations, 43 views per combination, nonintegral and negative coordinates, partially intersecting crop and media boxes, and input units of 0.25, 1.375 and 192. The largest sheets require output scaling. Each source goes through the real static writer for both output editions, a reordered full document and two shorter selections.

An independent calculation measures the physical coordinates from the new media box. In 36 copies it checked 39,732 destinations, including 93,324 operands, and 130,032 coordinates in link rectangles and quadrilaterals. The largest measured absolute error was zero for these binary fractions. MuPDF 1.28.2 matched all 14,448 bookmark levels, titles and page targets and all 10,836 local link targets. pypdf 6.13.2 in strict mode also checked the 14,448 named definitions. [The independent graph audit](../tools/PdfCheck/navigation_audit.py) walks all new owner references, limits, page indices, modes, perimeters, counts, sibling relationships and allowed dictionary entries. It rejects foreign references, repeated owners and active actions.

The regression inputs include both tree types, 4,100 name keys, 134 discontinuous page labels, equal text in different encodings, a 73-level outline, rejection of a 100-level outline, minute decimal coordinates, invalid operands, unreachable targets and unrelated page scenes. [The actual-copy tests](../tools/PdfCheck/test_navigation_copy.py) repeat the coordinate calculation for two configurations on every run.

## Corpus and distant targets

The full [static comparison](../tools/PdfCheck/static_compare.py) with `--navigation --pages 24 --dpi 24` examines consecutive page selections. It checks both editions and independently walks each resulting graph. All 14,370 outputs passed validation without recovery, warnings or deprecations. They contain 52,336 pages, 351,876 indirect objects and 366,246 cross-reference slots. The 6,512 originals have 26,924 pages. Copy permissions excluded one 756-page input in all 32 of its selections. The largest measured page size difference was 0.0000391 point.

| Observed in the consecutive selections | Count, both editions |
|---|---:|
| Link annotations | 30,246 |
| Activation quadrilaterals | 2,484 |
| Outline items | 27,258 |
| Outline items with a target | 25,298 |
| Byte-string destinations | 922 |
| Legacy destination keys | 804 |
| Page label ranges | 202 |
| Number tree nodes | 146 |
| Name tree nodes | 28 |

A short consecutive selection can miss a link to a distant page. [The endpoint comparison](../tools/PdfCheck/navigation_real_compare.py) therefore constructs a second set of selections from the MuPDF source graph. It includes every permitted page and both ends of each local page link together at least once. Each selection is in reverse page order. Repeated links and their order must match, even for equal source and target numbers. It retains an otherwise untargeted outline ancestor if a selected descendant survives. It compares all resulting levels, titles and page numbers. The 36 MiB target is an estimate based on earlier output sizes. A decode limit triggers subdivision and a new endpoint coverage check.

There were 31 permitted reference files containing 11,503 pages, 65,017 local page links and 12,667 outline items. The 416 new files contained 46,728 page occurrences, 195,274 local link targets and 75,894 outline items, of which 72,308 had direct targets. All matched. Both editions covered the same selections. No split at the decode limit was needed at this estimate. Repeated endpoints mean these totals are larger than the original counts.

For all 13 files with labels, the final comparison used the number tree and the original string bytes, including UTF-16BE, PDFDocEncoding and the UTF-8 signature in PDF 2.0. All 4,618 output labels matched the independent calculation. MuPDF agreed on every output label. On the same single-page source in each comparison it displayed the initial UTF-8 signature bytes as part of the prefix. The ordinary high-level string conversion of the other reader also preserved the prefix bytes as characters. The two source differences are recorded separately. [A regression test](../tools/PdfCheck/test_product_roles.py) reproduces the case with synthetic Latin and Greek prefixes. The output comparison now decodes raw prefix bytes for every labelled source.

No generated copy of a reference publication is distributed. The comparison records counts, numeric locations and version information. These checks cover locally resolvable navigation in visual copies, with the omissions and resource limits described above.

## Lookup value placement

Rebuilt destination arrays and page-label dictionaries now have their own object numbers. The [tree tests](../tools/PdfCheck/test_lookup_depth.py) follow those references in both output editions. [Navigation cases](../tools/PdfCheck/test_navigation_copy.py) require indirect composite values even below intermediate branches. The independent graph check follows each reference before validating the destination page or label properties. Corpus totals above describe the measurements made with the indicated earlier builds.
