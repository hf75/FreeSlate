# Image validation and measurement

These checks apply to FreeSlate as a file inspector, reader and renderer of PDF 1.7 and 2.0. They extend the [image codec comparisons](pdf-filter-results.md), [stream filter checks](pdf-pipeline-results.md) and [mask rendering checks](pdf-graphics-results.md). A source that cannot be read, decrypted or decoded within the supported bounds cannot be certified by a successful dictionary check.

## Image census

`PdfDocument.Validate` returns the number of indexed image XObjects in `Images.Images`. The counters for masks, colour keys and alternates describe dictionary entries. One image can provide more than one such entry. The packed, streamed, JPEG, JPEG 2000 and JBIG2 counters describe completed sample inspections, with remaining objects in `Unverified`. An inspected image can still have a dictionary violation. The inline counters refer to actual inspections of content programs. Raw sample bytes and the original image are absent from this report.

The inspector checks the final image stage separately from prior byte filters. It rounds **each** packed row up to a whole byte and tests lengths before converting colours. It reads through a compressed stream to its terminator. Stopping at the last displayed sample would miss excess rows and truncated or surplus compressed material. Even unpainted images receive the checks. The per-image limit of 40 million pixels or 100,000 samples in either direction precedes packed-plane expansion. A separate 160-million-pixel budget applies to added terminal decodes, and to inline entropy checks. The normal document and content limits also apply.

A mismatching or missing PDF size does not suppress entropy checks for a recoverable JPEG frame, JPEG 2000 SIZ grid or JBIG2 page. DNL and final-stripe markers can supply missing line counts. JPEG 2000 masks use component precision from the decoded data. The decoder checks opacity association to all ordinary colour channels and ignores a separate soft mask when embedded opacity is active. The mask shape, colour-key bounds and preblended matte use the parent components, including the base of an indexed palette. A stencil ignores forbidden colour-space and mask entries at paint time. A referenced thumbnail can omit Subtype under 12.3.4.

PDF 2.0 inline images require an integer Length or L excluding delimiters. PDF 1.7 has no such requirement. Tests cover duplicate full and abbreviated keys, the last filter's separator, split content streams and unused Type 3 glyphs. Optional-content membership is checked on alternate dictionaries as well as on image streams. The display and print selection rules are edition specific. See the [PDF Association corrections to clause 8](https://pdf-issues.pdfa.org/32000-2-2020/clause08.html) for issues 3, 19, 20, 79, 215 and 366.

The inline payload threshold counts 4,096 encoded bytes, excluding the surrounding delimiters. The 4,097-byte fixture yields a legacy violation and a PDF 2.0 portability advisory. A compressed sample with 16,384 bytes after expansion stays below the threshold. Additional cases distinguish binary separators from the two ASCII-filter exceptions, compare the terminal predictor depth with the actual sample layout and keep the caller's paint for an indirect image mask in an uncoloured cell.

### File comparison

The test corpus contains 6,512 files and 26,924 examined pages. The comparison tool checks the file hash before inspecting the current xref with PyMuPDF 1.28.2. It also checks exceptions with pypdf 6.13.2.

| Observation | Result |
|---|---:|
| Indexed image streams | 8,754 |
| Soft-mask entries | 2,804 |
| Stencils | 5 |
| JPEG payloads | 775 |
| Packed sample grids | 7,979 |
| Grids verified in memory | 7,509 |
| Grids verified by the row decoder | 468 |
| Grids with extra samples | 2 |
| Inline inspections completed | 3,988 of 3,988 |

MuPDF returned 2,118,679,847 bytes for the packed images, two beyond the total implied by the grids. Both extra bytes are LF inside the declared encrypted payloads of Adobe's public PDF 1.7 edition. Object 65326 has two decrypted bytes for one eight-bit Separation sample. Object 113666 has nine bytes for an eight-by-eight one-bit stencil. Each has a separate line ending outside the data before endstream. pypdf and MuPDF agree on both lengths, and the two native findings identify the same objects. This accounts for one additional issue category in one file and no change of overall outcomes against the preceding filter run. This comparison checks sample extents. It cannot establish colour accuracy.

### Synthetic comparisons

Production files in this corpus do not exercise alternate images, colour-key masks, JPEG 2000 or JBIG2. Synthetic tests include positive and damaged codestreams, explicit and soft masks on different grids, opacity with multiple associations, malformed palette ranges, hidden layers and missing files. The [codec report](pdf-filter-results.md) records limits on extended profiles, including mandatory JBIG2 extensions and high-throughput JPEG 2000 outside the PDF baseline.

For 384 unpainted JPEG and JPEG 2000 images, MuPDF and pypdf exposed identical encoded data. Pillow 12.0.0 with JPEG 8.0 and OpenJPEG 2.5.4 decoded the intrinsic sizes. All 192 JPEG 2000 images used deliberately mismatched dictionary depths. The observed dimension and colour-key errors match the actual grids and eight-bit sample range. Another 512 OPI proxies varied crop bounds and parallelogram vertices. Shapely 2.1.2 checked the geometry after both COS readers agreed on the numeric arrays. Across eight files, the native inspector returned exactly the expected 544 errors by code and object number.

For OPI 1.3 and 2.0, 14.11.7 checks version key, proxy kind, external specification, byte and text types, geometry, grey tables, inks, TIFF attribute pairs, inclusion quality and overprint controls. An OPI 2.0 proxy is a form XObject. OPI is deprecated in PDF 2.0. FreeSlate uses the local proxy for display and never invokes an OPI server. The comparison cannot verify the placement, resolution or contents of an inaccessible external file.

## Measurements and geospatial registration

The 12.9 and 12.10 checks apply to page viewports and supported annotations as well as image and form owners. The validation report returns counts in `Measurements` without coordinates, point attributes, scale strings or WKT. The reader APIs require permission to extract content.

* `MeasurePage(page, x1, y1, x2, y2)` uses default page user space and returns the last viewport containing the first point. If that viewport has no rectilinear measurement it returns null. The first corner or the explicit origin and the two axis directions determine the signed coordinates. The result gives start, end, deltas, segment length, area of the axis-aligned rectangle, signed angle and slope. Missing angular or slope formats yield no corresponding display value. When a separate Y scale has no CYX conversion, distance, area and angle stay undefined. A slope can still express a rate in unlike dimensions. Undefined vertical slopes and zero-length directions are null.
* Each value retains the raw quantity in its largest declared unit, the unit name and a display string. Fractional remainders pass from larger to smaller units. The last format chooses decimal, fraction, rounding or truncation, with the specified separators, affixes and fixed denominator or decimal places. The implementation uses left-to-right concatenation, including the default spaces around the labels. Decimal ties round away from zero. Repeating decimal output is bounded at 15 places. Up to 64 unit definitions, 4,096 bytes per label, 128 KiB of label input and 65,536 display characters per quantity are supported. Locale-specific bidirectional layout is left to the host.
* `MapRegistration(objectNumber)` and `PageMapRegistration(page, viewportIndex)` expose local/global pairs, coordinate systems, display units, boundary, projected matrix and standard numeric point attributes. Page numbers start at one and viewport positions at zero. `MapPosition(page,x,y)` accepts default page coordinates. `PdfMapRegistration.Locate(x,y,z)` takes local unit coordinates or the 3D view's world coordinates. Geographic order is latitude then longitude. Projected order is easting then northing. The projected row-vector matrix takes precedence over control points. A geographic system ignores this matrix. The [clause 12 corrections](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) cover local point arrays, matrix interpretation and 3D owners.
* In 2D the boundary includes its edges. No point is returned outside it. In the absence of a usable projected matrix, exact controls are usable and interpolation is limited to a nondegenerate affine fit agreeing with every 2D control within a scaled tolerance of 1e-10. Conflicting controls cannot produce a unique answer. A 3D query without a projected matrix requires an exact match. There is no arbitrary warp, ellipsoidal distance calculator or implicit elevation conversion. Control and polygon sizes are limited to 100,000 points each. There are limits of 4,096 clouds and one million cells including row and column overhead.
* Native display conversion covers identical systems and the [WGS 84 and Web Mercator pair](https://proj.org/en/stable/operations/projections/webmerc.html) by EPSG codes 4326 and 3857, within the [published extent](https://epsg.io/3857). [UTM conversion](../src/FreeSlate/Pdf/MapProjections.cs) also handles WGS 84 zones 1–60 north and south (32601–32660 and 32701–32760) and ETRS89 zones 28–38 north (25828–25838). The horizontal calculation follows the sixth-order [transverse Mercator series](https://proj.org/en/stable/operations/projections/tmerc.html) and preserves the third coordinate. It covers the ordinary six-degree strips and the widened Norwegian and Svalbard zones. It does not check national boundaries. No implicit datum or vertical transformation is applied. Unsupported pairs retain the definitions and source position with null display coordinates. The WKT reader checks bounded ASCII structure, paired delimiters, escaping, required top-level components and the declared kind for WKT1 and WKT2. See [OGC 12-063r5](https://docs.ogc.org/is/12-063r5/12-063r5.html) and [18-010r11](https://docs.ogc.org/is/18-010r11/18-010r11.pdf#page=57). It does not consult the EPSG registry at runtime or verify every nested parameter and datum.

### Independent numeric checks

PROJ 9.8.1 via pyproj 3.8.0 with networking off generated 6,198 current geographic 2D, geographic 3D and projected WKT2 entries from its bundled EPSG database, version 12.029. The three groups contain 611, 241 and 5,346 entries. Names in 3,083 definitions needed ASCII substitution before re-parsing by PROJ. Fourteen GDAL and fourteen ESRI WKT1 controls bring the positive count to 6,226. Another 132 cases used damaged syntax or a mismatched declared kind. The native decisions agreed on all 42 input PDFs.

Shapely 2.1.2 with GEOS 3.13.1 and NumPy 2.4.4 checked 1,168 segments including all four axis orientations in both editions. Length, area, 1,160 angles and 1,149 slopes matched within 1e-9 absolute or 1e-12 relative tolerance. All 242 points outside a concave boundary were excluded. For the 397 forward and 397 inverse transformations inside or on the boundary, the maximum difference from PROJ was below 1e-8 metres and 1.5e-14 degrees. These differences measure computational agreement on synthetic controls. They say nothing about surveying accuracy or the accuracy of author-supplied registrations.

## Reproduction

Build the release CLI and run the [regression and corpus checks](pdf-conformance.md). Set `PDFCHECK_DLL` when testing a separate build. The first command takes the common prefix of the generated, external and spec JSONL reports. The other comparisons use only synthetic PDFs. Install the reference libraries in a test environment, without adding them to the application.

```powershell
$env:PROJ_NETWORK = 'OFF'
python -B tools/PdfCheck/image_plane_compare.py --corpus artifacts/pdf/thumbgrid --out artifacts/pdf/thumbgrid-image-planes.json
python -B tools/PdfCheck/image_conditions_compare.py --out artifacts/pdf/thumbgrid-image-conditions.json
python -B tools/PdfCheck/coordinate_compare.py --out artifacts/pdf/thumbgrid-coord.json
python -B tools/PdfCheck/measurement_compare.py --out artifacts/pdf/thumbgrid-measure.json
```

[The display conversion comparison](../tools/PdfCheck/map_display_compare.py) used pyproj 3.8.0 with offline PROJ 9.8.1. All 131 supported UTM codes were exercised through PDF 2.0 viewport registrations with corner, centre and seeded interior positions. The maximum absolute coordinate differences across 3,022 forward and 3,022 inverse cases were 5.59 × 10⁻⁹ metres and 5.69 × 10⁻¹⁴ degrees. These figures measure agreement on synthetic coordinates. They say nothing about the survey accuracy of a map. [Additional controls](../tools/PdfCheck/test_map_display.py) exercise different datums, invalid zone numbers, off-grid points and height preservation in 3D and RichMedia annotations.
