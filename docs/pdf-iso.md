# ISO 32000 review by edition and clause

Both core editions are available for local review. FreeSlate still has open requirements in each edition. The [implementation report](pdf-conformance.md) describes the product roles and the [review register](pdf-open-items.md) records evidence and limitations for the catalog scopes.

The [individual review](pdf-requirements.md) links positions within the local sources to examples and records limitations and open questions separately. Each location has an edition, clause and one-based ordinal. The report lists unassigned locations explicitly. The source words, watermarks and annotation identifiers stay out of the location index.

## Finding a provision

| Edition | Local source | PDF pages | Printed page to PDF page | Section locators | Table locators |
|---|---|---:|---|---:|---:|
| ISO 32000-1:2008 | Adobe public edition, `spec/downloads/pdf/PDF32000_2008.pdf` | 756 | add 8 | 825 | 392 |
| ISO 32000-2:2020 | Sponsored edition with Errata Collection 3, `spec/pdfs/ISO_32000-2_sponsored_EC3.pdf` | 1,023 | add 15 | 1,033 | 444 |

Offsets apply to the printed body and annexes. [Sections](../catalog/format/pdf/sections.tsv) follow the bookmarks and add 48 and 71 numbered definitions. In the newer edition the index incorporates two new subheadings, the two provisional definition labels 3.xxx and 3.yyy from EC3 #149 and changes to section numbers. [Tables](../catalog/format/pdf/tables.tsv) point at the first page of the caption or, for a supplemental table, the insertion site. Table 5 begins on printed pages 20 and 32. The corresponding PDF pages are 28 and 47. Look at continuations, notes and the surrounding clause as well.

The [correction lookup](../catalog/format/pdf/ec3-locations.tsv) retains base and effective numbers, the issue, PDF page of the change and any supplement. It includes public-key permissions (#196), collection navigators (#477), structure content (#452), links and interlinear annotations (#133) and the two tables in Annex O (#700). The parser also recognises Tables L.1 and L.2. The four added tables are 125a, 323a, 352a and 409a. Replacement pages such as the corrected Table 377 do not add a second table. The word counts below still refer to the underlying printed text.

The [PDF 1.7](../catalog/format/pdf/markers17.tsv) and [PDF 2.0](../catalog/format/pdf/markers20.tsv) indexes count selected modal words and entry flags by printed page and nearest preceding heading. They are search aids. A word can occur in an example, a single sentence can impose several conditions, and tables and algorithms can impose requirements without any of these words. The counts omit annotation text, rasterized text, the bibliography and EC3 replacement pages. Page layout and extraction order can affect attribution. Review the original text at each location.

### Corrections and other publications

* Review [EC3 markup and supplements](../catalog/format/pdf/ec3.tsv) on the indicated **PDF page**, including correction annotations and replacement material from page 1004 onward. The index counts identifiers in annotation subjects and supplement headings. A reply or an unnumbered note can lack its own identifier.
* The [online issue index](../catalog/format/pdf/errata20.tsv) retains links into the [PDF Association corrections](https://pdf-issues.pdfa.org/32000-2-2020/) and their publication statuses where available. In this snapshot 358 identifiers occur in both indexes, seven only in the EC3 index and sixteen only online. Check the original issue, wording and status before applying a difference. A web-only entry may be newer than EC3. An unmarked item gives no approval evidence.
* [External references](../catalog/format/pdf/references.tsv) records 80 identifiers for 1.7 and 82 for 2.0. It follows clause 3 for 1.7 and clause 2 plus the [reference directory](https://pdfa.org/iso-32000-normative-references/) for 2.0. The [role and publication review](pdf-roles.md) distinguishes applied, limited, passive and external use. The evidence check verifies the edition, disposition and local example for each non-external record. The reference register does not certify third-party implementations. The public [source manifest](../catalog/format/pdf/sources.json) also pins the Adobe file hash.
* The supplied [sponsored bundle](https://www.pdfa-inc.org/product/iso-32000-2-pdf-2-0-bundle-sponsored-access/) includes five additional ISO technical specifications (32001 through 32005), three application notes, PDF Declarations and Well-Tagged PDF. Track their applicability separately. Keep the individually marked files local. Both source directories are ignored by Git.

### Publication names in PDF 2.0 clause 4.2

These are the initial reference bindings for printed pages 15–16. Verify each use against the edition and applicable corrections before testing dependent behaviour.

| Term | Publication or collection |
|---|---|
| UCS, UCS-2 | ISO/IEC 10646 |
| JPEG | ISO/IEC 10918 series |
| XFDF | ISO 19444-1:2019 |
| RDF | RDFa Core 1.1, third edition |
| sRGB | IEC 61966-2-1:1999 with Amendment 1:2003 |
| Group 3, Group 4, CCITT facsimile | ITU-T T.4 and T.6 |
| TIFF | Adobe TIFF 6.0 |
| XMP | ISO 16684-1 |
| Adobe-Japan1, Adobe-Japan2 | Adobe-Japan1-7, Adobe-Japan2-0 |
| Adobe-GB1, Adobe-CNS1, Adobe-Korea1 | Adobe-GB1-5, Adobe-CNS1-7, Adobe-Korea1-2 |
| DSA | FIPS 186-4 |
| PKCS #7 | RFC 2315 |
| SHA | FIPS 180-4 |
| CAdES | ETSI EN 319 122 parts 1 and 2, V1.1.1 |
| PAdES | ETSI EN 319 142 parts 1 and 2, V1.1.1 |

## Review sequence

The [chapter register](pdf-chapters.md) groups headings and their direct links by edition. Use the [individual register](../catalog/format/pdf/requirements.tsv) for obligations. A dash in an edition column means that this row makes no mapping for that edition. It does not decide whether some parallel rule applies elsewhere. Paths are relative to `src/`. A test reference identifies one method in the discovered Python suite. A row with all three evidence fields blanked by dashes is an open review task. A test may exercise one edition or one branch of a rule shared by two editions. Further evidence must cover each applicable version and condition.

| PDF 1.7 | PDF 2.0 | Work now recorded | Remaining review |
|---|---|---|---|
| 1, 2 | 1, 6 | [Reopened reader, writer and combined-product workflows](pdf-roles.md) in both editions. Rendering and optional content interaction have separate 2.0 requirements. | Review each supported operation, including access permissions, updates, annotations and every optional content interaction. |
| 3 | 2 | 162 publication identifiers, edition-specific dispositions, locators and local application examples | Check further application-specific provisions in the referenced publications. |
| 4–6 | 3–5 | Numbered terms and notation locations, historical version context | Check each term and abbreviation against its use. Apply feature version checks to the effective file version. |
| 7.1–7.3 | 7.1–7.3 | Whitespace and comments, numeric and name syntax, literal and hex strings, arrays, dictionaries, streams and references | Finish per-entry type checks, limits, reference errors and error handling across content, streams and indirect objects. |
| 7.4 | 7.4 | [Filter declarations, byte comparisons, caller-supplied files and chained image stages](pdf-pipeline-results.md), unpainted JPEG, JPX and JBIG2 data, progressive scans and end markers | Bound larger expansions and unknown extensions. See the [image codec comparisons](pdf-filter-results.md). |
| 7.5 | 7.5 | Header and binary marker, 20-byte rows, free chains, combined index, trailer inheritance, object streams, hybrid updates, damaged tails and verified revision boundaries. Rotation updates preserve source prefixes and use table or stream indexes. | Check all trailer entries across revisions, reserved object cases, encryption interactions and linearized updates. |
| 7.6–7.8 | 7.6–7.8 | [Password roles, RSA and ECDH recipient permissions, per-filter grants, deferred attachment decryption and encrypted updates](pdf.md#encrypted-updates), presentation requirements, document tree, inherited page boxes, page rotation and [per-invocation resource selection](pdf-content-results.md) | Review other dictionary conditions and unresolved contexts of detached programs. The additional technical specifications have separate applicability conditions. |
| 7.9.2–7.9.4 | 7.9.2–7.9.4 | Text signatures and malformed Unicode, embedded language ranges, decoded text stream values, calendar and zone checks | Review each text, byte and ASCII field in its own context. Verify language codes, malformed escapes and all date grammar branches. |
| 7.9.5–7.9.7 | 7.9.5–7.9.7 | Rectangle ordering, degenerate art boxes, numeric and bytewise tree ordering, key limits and page label ranges | Check every consumer of rectangles and trees, including degenerate geometry and damaged subtrees. |
| 7.10 | 7.10 | Calculation and branch tests for all Type 4 operator groups, selected sampled, exponential and stitching checks | Review function algorithms, numeric precision and limits. |
| 7.11 | 7.11 | Byte-level paths, relative URL paths, platform conversions, active file specifications, Unicode names, Mac resource forks, related streams, file parameters, rich media and collection fields | Review remaining specification contexts, platform and URL edge cases, character sets, embedded payloads and changes across saves. |
| 7.12 | 7.12 | Prefixes, direct entries, version limits, integer levels, documentation URLs, revision strings and the declarations for ISO/TS 32001 through 32004 and active use of AES-GCM and PDF MAC | Verify registrations, object-level version gates and extension-specific requirements separately. |
| 8.1–8.5 | 8.1–8.5 | Page and device transforms, concatenation across streams, state dictionaries, dash periods, path construction, point caps, fills and clips | Verify the full state transition table, device-dependent stroke adjustment and interactions with masks and patterns. |
| 8.6 | 8.6 | Unused colour space resources, invalid device defaults, ICC channel count, tint function dimensions, vector DeviceN alternate colours with up to 64 calculator inputs, DeviceN colourants, process space, ink solidities, printing order and dot gain function dimensions | Complete profile and output intent coverage. Check process and spot plates and the actual effect of mixing hints on print. |
| 8.7–8.11 | 8.7–8.11 | [Image grids, codestreams, alternate visibility, masks and proxies](pdf-image-results.md). Unpainted tiling and shading resources, mesh parameters, XObject subtypes, JPX mask modes, form proxies, optional content associations, VisiblePages in shared programs and Print usage on actual copies | Verify all sampling and pattern geometries, imported page semantics, image alternatives and optional content interactions. |
| 9.1–9.4 | 9.1–9.4 | Glyph clipping, text knockout scope, scaled character and word spacing, leading, rise, line matrices, quote operators and vertical positioning | Review text and graphics state combinations, vertical scripts and unusual transforms. |
| 9.5–9.10 | 9.5–9.10 | Simple width intervals, Type 3 dictionaries, CID descendants and metric ranges, font descriptor program selection, Unicode stream type and selected mappings | Review mandatory entries and exceptions per font type, font program internals, subset naming, substitutions and CMap inheritance. |
| 10 | 10 | Overprint preview, integer screen parameters, dimensions of transfer and black generation functions, flatness, smoothness and stroke adjustment | Verify output devices, screen origins, continuous transfer behaviour, black generation and colour management. |
| 11 | 11 | Group opacity, text knockout, transfer functions and unused soft mask dictionary checks | Verify mask, blending and backdrop combinations, including device-dependent colour behaviour. |
| 12 | 12 | Navigation, rendition action targets, appearances, annotation flags on printed copies, stored thumbnails, signed revisions, form permissions, [field dictionaries, signature constraints and XFA packets](pdf-field-validation-results.md) | Review annotation subtypes, host actions, external policies and rights management against the individual register. |
| 12.8 | 12.8 | [Offline integrity, trust, revocation, timestamps, transforms and legal inventory](pdf-signature-results.md). The implementation distinguishes an unverified claim, a covered prefix and subsequent permitted changes. | Check remaining policy combinations, writer obligations and unsupported external signing profiles separately. |
| 12.9 | 12.9–12.10 | [Rectilinear measurements and geographic, projected and 3D registrations](pdf-image-results.md#measurements-and-geospatial-registration) | Keep coordinate-system conversion, interpolation and precision limits explicit. |
| 13 | 13 | [Local multimedia, clocks and 3D](pdf-media-results.md), selectors, sections, sound, movie, slideshows, appearance, state, controls and configuration checks | Platform codecs, physical devices, external model features and embedded programs are outside the measured set. |
| 14 | 14 | Identifiers, [XMP and Info reconciliation, resource metadata and page pieces](pdf-metadata-results.md), tagged structure, integer MCIDs and parent keys, structure element text types and encoding | Complete accessibility, structure relationships, associated files, printing and other document interchange obligations. |
| B, C, D, E, F, I | D, E, F, I, K, L | Normative annex inventory, both F.4 hint streams, numbered page reads, XFA deprecation and value diagnostics | Finish exceptional operands and numeric limits in 1.7, encodings, name registration or extensions and compatibility. Review hint dependencies outside tested layouts, supplemental XFA schemas and structure relationships. |
| — | O | [Ordered identifiers, local opening parameters, scaled highlights, comment selection and search cells](pdf.md#opening-a-pdf-at-a-fragment). Explicit attachment opening and caller-bound FDF and XFDF imports. | The viewer declines automatic file access. Search depends on the available text mapping and physical cells. |
| — | Q | Page inspection at paint operators, state restoration, tiling patterns, form groups, image soft masks, annotation blend modes (EC3 #51), appearances and Type 3 procedures | Independently qualify unusual combinations of optional content, patterns, inactive appearance states and recursive resources. |

### File and revision structure

The [file checks](pdf-file-results.md) cover the interaction of sections 7.2–7.5 with page dictionaries, tree keys, private page data and permanent identifiers. Cross-reference offsets and the original byte prefixes were compared with independent parsers. Repaired indexes and histories beyond the inspection budget have a separate status.

### Architectural limits and portability

The 1.7 normative Annex C includes recommendations as well as a file-size constraint for conventional cross-reference tables. The 2.0 Annex C is informative. We report a first example for each implemented compatibility check separately from file errors and processing limits. A 2.0 document is not subject to the 1.7 page size, thumbnail or magnification advice.

| Scope | Exercised cases and remaining limits |
|---|---|
| C.2 primitives | Signed 32-bit endpoints, real underflow and overflow relative to the approximate single-precision interval, decoded names through 128 bytes and content strings through 32,768 bytes. General strings outside content programs have no such advice. The renderer retains double precision. |
| C.2 state and colour | The 29th nested save and the 33rd DeviceN component trigger advice. The calculator permits 64 inputs in a vector tint transform. Sampled functions, image samples and the plate preview have separate limits. CID interval checks use the 65,535 endpoint. |
| C.2 view and paper in 1.7 | MediaBox dimensions use default user units and the nearest inherited definition before rotation and UserUnit scaling. The tests bracket 3 and 14,400 units, 106 thumbnail samples and explicit zoom factors 0.08 and 64. Null and zero zoom preserve the existing view. For uncropped Letter and A4 pages within one physical point of standard size, the 1.7 scale check accepts either orientation and rounds each eighth to either adjacent integer. It checks every page owner before reusing a thumbnail decode. Attachments, folders and nonstandard papers have no one-eighth scale check. |
| C.2 in 1.7 and C.4 in 2.0 | The file scanner identifies object headers, endobj and endstream keywords away from a line start and potential false endstream delimiters at the start of stored payload lines. It recognizes CR, LF and CRLF, excludes decoded data, and reports the byte offset. The catalog can change the applicable clause after the first object has been read. |
| C.1, C.3 and 2.0 C.4 | Ordinary input is limited to 256 MiB and the index to two million entries. The index falls short of the 1.7 guidance of 8,388,607 indirect objects. Ordinary loading stops short of ten-digit offsets. The [stored-stream API](pdf.md#reading-stored-stream-bytes-by-range) separately exercises wide offsets on sparse files above 10 GB. Cross-reference streams are independent of the ten-column limit. The reader accounts for stream storage and decoding against its 512 MiB work budget. Earlier exhaustion can result in an incomplete report. A limit is never a successful validation. |

The line layout checks found one payload with an apparent delimiter in the 6,512-file input set. In the local EC3 copy, object 18515 contains a stored line starting with `endstream` 223,324 bytes into a 237,459-byte Flate stream. pypdf and MuPDF agreed on the complete bytes and the real closing marker immediately after the following CRLF. All eight synthetic combinations of payload line starts and PDF editions also preserved the exact bytes in both readers, even with an embedded object marker. The observation changes no file verdict. A comment hiding an actual object header is a separate syntax error.

### Developer names

The [Adobe PDF Name List](https://github.com/adobe/pdf-names-list) publishes second-class developer prefixes. On 17 December 2026 both the [CSV](https://github.com/adobe/pdf-names-list/blob/master/ISO%20PDF%20Registry.csv) and [workbook](https://github.com/adobe/pdf-names-list/blob/master/ISO%20PDF%20Registry.xlsx) yielded the same 110 distinct four-byte names. Only 106 would remain after lowercasing. The [local index](../catalog/format/pdf/developer-prefixes.json) retains the source URL, hashes and case-sensitive identifiers. Older listings can be private. Absence from the snapshot is inconclusive.

[The offline check](../tools/PdfCheck/name_registry.py) writes temporary catalog declarations with all name bytes hex escaped. The inspection and validation APIs preserve the expected registration status in declaration order, including `ISO_`. A four-byte unknown prefix stays unverified and a five-byte key causes an error. Real declarations require review of their actual extension semantics. A scan of the local specification files with MuPDF found no catalog Extensions dictionary, so this check relies on generated inputs.

In Annex E the [developer name check](pdf-edition-results.md) distinguishes a four-byte prefix followed by an underscore in 1.7 from an underscore or colon in or immediately after the prefix in 2.0. It respects open dictionaries and data nested under private keys. EC3 issues 229 and 340 clarify exceptions elsewhere in the specification and reserve `XX` for private use. Unknown namespaces and unlisted prefixes require individual review.

Run `python -B tools/PdfCheck/name_registry.py --verify-reader --lookup ISO_` using the saved index. To check upstream sources locally, save them as `spec/downloads/pdf/ISO-PDF-Registry.csv` and `spec/downloads/pdf/ISO-PDF-Registry.xlsx` and add `--check-sources`. For a deliberate update, replace `--check-sources` with `--refresh`. The tool reads only local files and never submits a registration.

### File specifications and developer extensions

The review of 7.11 and 7.12 now has an example for each indexed heading in these sections. In 1.7 this covers 14 headings for file specifications and five for extensions. The corresponding counts in 2.0 are 11 and seven. Individual requirements within those headings still need review, including conditions on other object types and extension registration.

| ISO 32000-1 | ISO 32000-2 | Implemented behaviour and test boundary |
|---|---|---|
| 7.11.1–2 | 7.11.1–2 | Interpret the bytes of a PDF string after lexical unescaping. Preserve escaped slashes, literal backslashes and empty components. A relative path uses the containing document's directory. The supplied base must be absolute. No host paths are accessed. |
| 7.11.2.3–4 | — | Check Table 43 conversions for DOS drive letters, shared volumes, paths without a drive, classic Mac and Unix names. The multibyte fixtures keep the original bytes. Host character-set conversion remains outside the helper. |
| 7.11.3 | 7.11.3 | Keep F bytes separate from UF text. Check the ID pair, FS name, V flag, description and EF and RF dictionaries. Type and indirect-reference requirements are checked in recognised contexts. The active-index API enumerates typed indirect dictionaries. |
| 7.11.4.1 | 7.11.4.1 | Verify stream parameters, sizes, dates and checksums. Mac file type and creator codes and a separate compressed resource fork have paired 1.7 cases. The 2.0 checks include modification dates on associated content and media type for rich media. |
| 7.11.4.2 | 7.11.4.2 | Check related name and stream pairs. Track both EF and RF when looking for orphaned typed embedded streams. |
| 7.11.5 | 7.11.5 | Distinguish an absolute URL in a dictionary from a relative file path with a URL base. The parser rejects malformed percent escapes and checks ASCII syntax. It cannot establish that the resource exists. |
| 7.11.6 | 7.11.6 | Check indirect collection items, typed fields, subitems and prefix text encoding. See [collection data, navigation and editing](pdf-collection-results.md) for 12.3.5 including 12.3.5.3 (EC3 #477). |
| 7.11.7 | — | Locate active indirect file specifications and preserve both file identifiers. The portfolio editor can move and rename embedded members. It never infers a new external location. |
| 7.12.1–2 | 7.12.1–3 | Check direct objects, developer prefixes and the array form available in 2.0. Preserve declaration order and decode revision text. |
| 7.12.3–4 | 7.12.4–5 | Apply edition-specific version bounds. Retain the prefix and base version alongside each integer extension level. |
| — | 7.12.6 | Validate the documentation URL against the corrected Table 49. Never download extension descriptions during inspection. |

The [file specification fixtures](../tools/PdfCheck/test_file_specifications.py), [attachment diagnostics](../tools/PdfCheck/test_attachment_validation.py), [extension declarations](../tools/PdfCheck/test_extension_declarations.py) and [edition controls](../tools/PdfCheck/test_editions.py) use synthetic inputs. See [the API examples](pdf.md#coordinates-file-specifications-and-extensions) for the returned values.

### Edition-specific examples

* The 1.7 platform conversion tables and maintenance procedure have dedicated entries. A typed indirect specification can be inventoried without following any external reference. [Invocation and historical checks](pdf-attachment-results.md) cover inline and untyped file specifications, URL resolution and the clause 14.13 association scopes. PDF 2.0 associated files require additional stream parameters. The validator also tracks streams reached through related files and media assets.
* BaseVersion uses both header and catalog constraints for 1.7 and the effective document version in 2.0. The documentation URL requirement follows the correction to Table 49 in issue 732. [Operation evidence](pdf-edition-results.md) is collected separately for the four technical specifications, including when a declaration is absent or mismatched.
* PDF 2.0 enforces the lower miter limit of one and zero phase for empty dash arrays. It excludes Lab from the DeviceN process dictionary. A legacy PostScript XObject may also use Form with Subtype2 PS. The reader keeps those programs inert in either edition.
* Installing TK between BT and ET is a file error under 1.7. PDF 2.0 requires the reader to ignore the entry there. The renderer retains the previous knockout setting and applies the other selected graphics parameters. The regression case compares the overlap of two translucent glyphs with the same setting installed outside the text object.

* The Type 4 compiler counts the outer brace pair as depth one. Sibling arms of an ifelse have the same depth. PDF 2.0 clause 7.10.5.3 constrains writers to 255 levels. The reader can evaluate deeper programs subject to the 8,192 instruction and 256 KiB source limits. The validator checks the effective edition, including unused functions.
* The binary comment after a header can contain its four high bytes anywhere in the comment in 1.7. Under the 2.0 correction for issue 272 they start immediately after the percent sign. A catalog upgrade affects this decision.
* A literal brace in a 1.7 name is a delimiter and needs an escape. Ordinary 2.0 names accept braces. Type 4 calculator functions still have their own procedure delimiters.
* The public-key subfilter adbe.pkcs7.s3 uses the revision 2 permission set. Its high reserved bits cannot authorize form filling or assembly. The s4 permission set includes the later bits. For both password and public-key security, a 2.0 writer must set bit 10 for older software. Assistive reading in 2.0 ignores the bit. These checks use the effective version after reading the catalog.
* A numeric token such as `1.0` is a real object even when it represents a whole value. The validator tracks that distinction independently of floating point arithmetic. Tests pair valid number fields with fields requiring integers.
* A stream may have a separator before `endstream` outside its declared extent. The Adobe reference has 184 Flate streams with a line feed **inside** that extent after the compressed member. Independent zlib decoding found a single unused LF for each. The fixture checks both positions. Keep reader recovery separate from the extent diagnostic.
* A single incremental index may omit older entries. Check the union of active entries, including supplemental streams, before reporting a gap. The ECMA-376 Part 2 and Part 3 examples have such findings. The Part 3 file uses adjacent compatibility trailers and supplemental streams.
* The UTF-8 byte order mark selects UTF-8 for a PDF 2.0 text string. In a PDF 1.7 text string those same bytes are PDFDocEncoding characters. Opaque keys and file identifiers must keep their original byte identity. The language tests cover a two-letter code with and without a two-letter country code.
* The validator uses the stored page count for label ranges, including when a dynamic form generates different display pages. A range without a numbering style can display only its prefix or an empty string. See Tables 159 and 161 respectively.

## Reproduction

The generated version table keeps the downloaded object index intact. [Local corrections](../tools/PdfCheck/generate_editions.py) include the PDF 1.4 introduction of uppercase `CA` on square markup, shared with circles under ISO 32000-1, 12.5.6.2. [Version tests](../tools/PdfCheck/test_editions.py) distinguish that opacity from the PDF 2.0 lowercase `ca` entry.

The source check requires Python, PyMuPDF and lxml. The existing public downloads can be reused. The optional download command also rebuilds the Arlington object index. Supply a locally licensed edition for the EC3 check. The normal regression suite reads the small indexes without opening the licensed documents.

```sh
python -B tools/PdfCheck/iso_index.py --bundle spec/pdfs
python -B tools/PdfCheck/catalog.py --spec
python -B tools/PdfCheck/iso_index.py --check
dotnet build tools/PdfCheck/PdfCheck.csproj -c Release -m:1
python -B -m unittest discover -s tools/PdfCheck -p "test_iso*.py" -v
python -B tools/PdfCheck/evidence.py --oracles --jobs 3 --out artifacts/pdf/chapter-evidence.json
python -B tools/PdfCheck/iso_chapters.py artifacts/pdf/chapter-evidence.json --summary docs/pdf-chapters.md --detail artifacts/pdf/chapter-review.tsv
```

### Parallel development and repeatable checks

The chapter register is shared. Review common behaviour once for each pair of corresponding clauses, then check edition-specific text, active markup, deleted text and table entries separately. A short test run exercises each change immediately. The full run can continue while another clause is edited. Use a fresh directory name for each build and checkpoint.

```powershell
python -B tools/PdfCheck/snapshot_build.py check01 --host-only
python -B tools/PdfCheck/check_checkpoint.py
python -B tools/PdfCheck/checkpoint.py check01 --build check01 --oracles --jobs 4 --reuse-process
```

First restore the normal project packages locally. The [snapshot build](../tools/PdfCheck/snapshot_build.py) reads the three project sources, linked resources, test programs and catalogs before compilation. It checks the input list and hashes a second time and retries if they changed during capture. The build runs inside `artifacts/pdf/builds/check01/` using the local .NET package cache. Its manifest records input hashes and the resulting assemblies. For temporary local runs, `--host-only` selects native libraries just for the current .NET runtime. Omit it for a portable build. Keep the output of any checkpoint you want to rerun.

The [checkpoint runner](../tools/PdfCheck/checkpoint.py) uses the captured tests, registry and program from the chosen build. It checks the build, inputs and binary hashes again on completion. The capture excludes standards, sample collections, credentials and private keys. Tests in each module retain their normal ordering. The runner schedules the largest modules first, reports completed modules immediately and includes elapsed times. With `--dll <path>` in place of `--build <tag>`, only the tests and catalog are frozen from the live tree. The resulting hashes cannot prove that the copied sources were used to compile an external binary.

The [combined review](pdf-combined.md) follows the 210 cross-cutting locations and 11 limitations from the earlier review. Run it against a complete checkpoint with oracle checks enabled. The [scope table](../catalog/format/pdf/crosschecks.tsv) selects companion obligations separately for each edition. The report checks both the directly linked cases and the wider scope and rejects changed registers, missing evidence or skipped tests.

```powershell
python -B tools/PdfCheck/check_combined.py
python -B tools/PdfCheck/iso_combined.py artifacts/pdf/checkpoints/check01/evidence.json --out docs/pdf-combined.md
```

Omit `--reuse-process` for one process per call. Running `python -B tools/PdfCheck/check_probe.py -v` independently compares results. For a targeted Python suite set `FREESLATE_PDF_REUSE=1` only for that suite. The default remains a fresh CLI process.

The optional worker handles up to 128 requests before recycling. Every operation reopens its inputs and applies the same assertions, timeout and permissions. It accepts a file for validation, inspection with a restricted set of local display and field options, a structure layout request with a separate JSON file, or one ordinary 72 dpi page. The page returns PNG, JSON and HTML through a pipe. The worker can also report revision history and document requirements, record events in a local test host or stage one revision in memory. The test runner writes returned bytes to its own fixture directory, exclusively creating the revision file. The worker never accepts output paths. Passwords, certificate settings, files over 8 MiB, exports, unsupported options, large page images, revisions over 16 MiB and rejected page or revision operations use separate processes.

One paired run of `check_probe.py` matched all eight test cases. Seven histories, requirement assessments and event sequences took 13.158 seconds with separate launches and 2.278 seconds with reuse. Five trial revisions took 9.585 and 1.918 seconds respectively. The comparisons reopen results and check the effects, including changed input files at the same path. These small batches measure process startup savings on one shared machine.

On 19 December 2026 eight paired validation and inspection requests took 20.326 seconds with separate processes and 2.515 seconds with reuse. A second run after widening use to 63 more call sites took 16.955 seconds and 3.251 seconds. Return codes, decoded JSON and diagnostics matched. Three paired layout cases alternated both inputs and four field checks confirmed that selections and edits did not carry over. Four page probes took 7.913 seconds and 1.691 seconds. The PNG, JSON and HTML files matched byte for byte. Timing and peak memory are excluded from equality checks on the command summary.

The same 67 tests in `test_field_buttons`, `test_field_hierarchy`, `test_field_events`, `test_appearance_iso`, `test_form_validation`, `test_field_ink`, `test_document` and `test_more` passed before and after extending reuse to inspection options and display. They took 318.237 seconds and 132.681 seconds on a machine shared with other builds. This comparison measures a particular mix of work. It does not predict the duration of a complete run.

Read the evidence, review details and chapter summary under `artifacts/pdf/checkpoints/check01/`. Before publishing an updated chapter report, repeat the build and verification on the final source and register. A green run on an older snapshot cannot establish that later additions passed.

The standalone `--bundle` command checks file presence, cover identifiers, expected page counts, page access and repair status for the eleven publications. It works offline and leaves the indexes untouched. The other ten publications are optional for indexing the 2.0 core edition. Pass `--ec3 PATH` for another local location of the core edition. Omit `--check` to regenerate the section, table, marker and issue indexes after reviewing a source change. Keep the hand-maintained references and individual register under review when that happens.

The evidence report stores test results, binary fingerprints, feature references and ISO input hashes. Under `iso.obligations`, `examplePassed` records one exercised example, `exampleDidNotPass` includes skipped or unsuccessful cases and `open` means that no example is linked. `sectionsWithoutDirectMapping` lists headings with no direct register row, including parent headings and informative annexes. Tests on child sections do not automatically close their parents. The runner rejects unknown clauses, duplicate identifiers, missing sources, unresolved or ambiguous test methods and changes to the indexes during a run. See [PDF usage and tests](pdf.md) for renderer prerequisites and the [measurement report](pdf-conformance.md) for corpus boundaries.

The chapter command checks the recorded catalog and ISO input hashes. Its TSV has one row per edition and section. Filter by chapter, then look up the rule IDs in the register. A row can have both passed examples and open records. Unmapped headings require a review of applicability. Table numbers locate captions and do not indicate that every entry has been checked.
