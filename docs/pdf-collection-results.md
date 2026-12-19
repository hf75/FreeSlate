# Portable collection checks

## Reader and viewer

ISO 32000-1, 7.11.6 and 12.3.5 and ISO 32000-2, 7.11.6 and 12.3.5 including 12.3.5.3 (previously 12.3.6, EC3 #477) cover the file data and presentation. The desktop viewer opens the portfolio on initial load. A hidden collection can be opened through **PDF-Optionen → Dokument → PDF-Portfolio öffnen**. Its initial member can be previewed even while navigation is hidden. The web export remains a static page representation. No attachment is handed off to a shell, network, plug-in or external viewer.

* `InitialAttachmentIndex` describes an exact byte match. `InitialItemId` and `InitialTarget` account for the difference between a malformed selector, a missing key and no files. The 2.0 fallback chooses the first sorted item for a well-typed unmatched key. PDF 1.7 uses the container.
* The details, tile and hidden views are available in both editions. The navigator selects the first supported layout. The PDF 2.0 filmstrip, free-form, linear and tree layouts offer a thumbnail strip, shuffled non-overlapping cards, a large first-page preview with metadata and an indented folder and file hierarchy. An unknown layout needs a standard fallback. A missing splitter uses the preferred orientation from View.
* Name-tree membership is independent of AF and annotations. Folder association parses the decoded decimal tag. An unusable key places the member at the root. When a formerly unknown ID becomes occupied, the writer preserves the root assignment. File display and sorting use UF then F, description, file parameters, and stored Length including encryption overhead. Numbers sort numerically, dates use their offsets and PDF defaults, and text uses ordinal order. Prefixes affect display alone.
* New folder and file names are checked by Unicode scalar count. Sibling comparison uses [Unicode full default case folding](https://www.unicode.org/Public/17.0.0/ucd/CaseFolding.txt) with the C and F mappings. Rebuild the table with [generate_casefold.py](../tools/PdfCheck/generate_casefold.py). Its two SHA-256 checks cover the source and [license](../src/FreeSlate/Pdf/Unicode-NOTICE.txt). The check includes expansions, final sigma, ligatures and non-BMP letters.

## Editing and preservation

The editor keeps stable member IDs while the display order changes. Reopen a saved file to obtain IDs for the new name tree. Sort changes are temporary until explicitly retained. Schema controls only allow editing declared editable values. Byte lengths are derived. An editable name or description updates the file specification, file dates update Params and other values go into CI. Editing one of several tree aliases isolates its file specification. An unaliased specification retains its identity for other uses. Folder IDs come from inclusive free ranges. Reparenting checks ancestry and depth. Only empty non-root folders may be removed.

Saving builds a revision in memory, checks permission and signature restrictions, preserves the source prefix and uses a new destination. **Removal is not secure erasure.** Earlier file bytes and independent associations can survive. The viewer reopens the proposed copy before writing. A nested window saves its own PDF separately. Editing a child does not replace the bytes in the original container. Other unsaved form and layer changes are independent of a portfolio revision. Encrypted payload wrappers cannot be repurposed as general portfolios.

## Reproducible results

The [independent comparison](../tools/PdfCheck/collection_compare.py) generated 16 PDF 1.7 and 16 PDF 2.0 revisions. Original bytes, application-private keys, initial member, sort, field cells, thumbnails, parent links, ID allocation and other name dictionaries were checked after saving.

| Measurement | Observed |
|---|---|
| pypdf 6.13.2 and PyMuPDF 1.28.2 | Both recovered all 6,158 payloads byte for byte. All 6,094 supplied file checksums matched. |
| Nested PDFs and visible pages | 32 nested collections reopened. All 32 containing page rasters matched their originals. MuPDF reported two revisions with no repair in each case. |
| Directory structure | 64 folders, 108 non-root limit pairs, up to three name-tree levels. The widest example contained 4,102 members. |
| Cross-reference offsets | All 12,520 entries pointed to the stated new object and generation. pypdf warned that the latest subsection did not start with object zero. ISO 32000-2, 7.5.4 and 7.5.6 specify incremental entries for changed objects. The comparison checked each 20-byte row directly against the PDF bytes. |
| Automated application checks | 28 additional Avalonia headless checks cover the seven modes, nested browsing, field editing, folders, saving, reopening, overwrite protection, explicit revealing and closing with work pending. Native file pickers were outside the run. |

The [24 initial controls](../tools/PdfCheck/test_collection.py) also cover binary, UTF-8 and UTF-16 keys, unknown IDs, cyclic and ambiguous trees, protected actions, password permissions, AES-CBC, AES-GCM, distinct embedded crypt filters and object stream catalogs. The 6,512-file comparison retained all page counts, issue codes and completion statuses.

```powershell
python -B tools/PdfCheck/generate_casefold.py --check
python -B tools/PdfCheck/collection_compare.py --out artifacts/pdf/collection.json
python -B tools/PdfCheck/viewer_fixtures.py artifacts/pdf/interactive
dotnet run --project tools/PdfViewerCheck -c Release -- artifacts/pdf/interactive
```

Bounds include 16 nested opens, 128 MiB cumulative container and member input, 65,536 folders, 4,096 schema fields, 256 sort keys and a one-million-unit collection work limit. A display batch contains at most 64 items. At most 12 PDF thumbnails are freshly rendered per batch. Locked, oversized or unrecognized media can have a named card without a live preview. Unknown custom navigator code stays inactive. These results concern the tested collection product features.

## File specifications and source relationships

For 7.11.3 and 7.11.4.2, `test_related_output.py` opens the new revisions in strict pypdf and checks the primary, the four named companions, the indirect shared array, their decompressed bytes, sizes and digests. The reader also checks indices, aliases and content hashes. Separate cases cover changes of base name across saves, a primary with only an F key, invalid extensions, failed encoding, removal before saving and both full and embedded-file-only encryption.

The related-file writer supports one shared primary with companion names derived by replacing its extension. An optional UF mapping shares the array with F. Existing sets with platform-specific or inconsistent mappings, noncanonical companion names, explicit crypt filters or ambiguous ownership are available for inspection but cannot be extended through this API. A group can have at most 4,095 companions. The session budget covers at most 65,536 edited companions, and the same byte limits as ordinary portfolio additions apply. Removing an item releases any pending related bytes. Existing bytes remain in prior revisions.

For PDF 2.0, `test_association_output.py` checks the two catalog and page targets. Each edited owner gets its own array and untouched entries keep their references. Ordinary relationship names, a public developer prefix, the MIME fallback, description and source modification date are checked after saving. The caller supplies the source time, written in UTC with second precision. The correct semantic relationship and completeness of a multi-file set depend on the caller's knowledge of the source. FormData requires an AcroForm. EncryptedPayload has a separate wrapper writer. There is no automatic access to an external path or network location.

```powershell
python -B -m unittest discover -s tools/PdfCheck -p test_related_output.py
python -B -m unittest discover -s tools/PdfCheck -p test_association_output.py
```

## Hierarchies, numeric order and wrappers

The folder reader, edit session, incremental writer and viewer use iterative walks. [The deep folder test](../tools/PdfCheck/test_folder_depth.py) follows 1,229 nested folders, moves a subtree and checks parent, child, sibling, free-range and member bindings in the saved document with pypdf. It includes indirect null endpoints. The [viewer check](../tools/PdfViewerCheck/Collection.cs) traverses a 125-level hierarchy over multiple batches, opens the deepest file and returns to the parent. Deep indentation and long breadcrumb prefixes are shortened on screen. Selection retains the full folder identity.

[Numeric tests](../tools/PdfCheck/test_portfolio_numbers.py) order collection columns and values beyond binary floating-point precision and verify both orders against Python Decimal. Values include neighbouring integers above 2^53 and distinct fractions that round to the same double. Sorting, editing and saving use the original decimal precision. For callers, `PdfCollectionValue.Text` supplies the exact value and `Number` is a floating-point approximation. `PdfCollectionField.WideOrder` retains an order value outside Int32.

For an unencrypted wrapper, the writer includes exactly one member and names it as the initial document. The reader accepts additional members and reports `WrapperMembers`. [Issue 529](https://github.com/pdf-association/pdf-issues/issues/529) removed the single-member constraint from [7.6.7](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html). The wording in 12.3.5.1 of the supplied edition still calls for a single entry. The [wrapper tests](../tools/PdfCheck/test_wrapper_members.py) keep that distinction visible and continue checking the hidden layout and initial member.
