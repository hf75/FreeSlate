# Incremental PDF copies

FreeSlate can append a save to a byte-identical copy of a supported existing PDF. This report covers reading the original, checking authorization, composing edits, producing one revision and reopening the result under ISO 32000-1:2008 and ISO 32000-2:2020 with EC3. See [viewer, CLI and C# usage](pdf.md#save-several-changes-together).

## What the writer accepts

* **Paper.** Set an absolute page rotation in quarter turns, a media, crop, bleed, trim or art box, or the number of points per default user unit. Page numbers start at one. Use finite, ordered rectangles in the unrotated coordinate system. The visible media and crop intersection must be nonempty and at most one million points along each axis. A missing crop follows a changed medium. An inherited crop is retained. The change is local to the leaf. Application data in PieceInfo remains intact and its page modification date is refreshed.
* **Form values.** Use the current document's committed field changes. The writer emits the field values, selected indices and required widget appearances. It never writes a new password value. [Form and XFA restrictions](pdf-form-results.md) still apply. XFA does not support replacement of fixed paper geometry or adding notes here.
* **Layer switches.** Save explicit switches only for the chosen configuration. Include radio-button peers where their state changed. Preserve other configurations and the optional content group identities. Store explicit on and off choices if the base is Unchanged. Keep usage-based, zoom, language and print decisions dynamic. A selected alternate configuration does not become the default.
* **Metadata and portfolios.** A [structured metadata edit](pdf-metadata-results.md) or an [edited portfolio](pdf-collection-results.md) can share the new revision. Both may update the catalog. Combine their keys in one patch. The collection session must belong to this exact document.
* **Notes.** On untagged fixed pages from PDF 1.5, add a Text annotation, reply or review state. Supply the author explicitly and separate paragraphs with CR. Rebuild a shared Annots list only for the affected page. Add one indirect note with its own name, page reference, title, dates and rectangle. A reusable normal appearance paints an upright yellow note without fonts or external resources. NoZoom and NoRotate pivot about its upper left corner. No author is inferred from host account data. A note with no reply target starts a new discussion.

A reply refers to an existing comment by its zero-based position in the original page's Annots list. Reject cross-page, cyclic, ambiguous, popup and subordinate group targets. Each author has separate Marked and Review histories. To update a state, select the original message. The writer links to the previous state for this person and model, including consecutive changes in the same save. Creating a note does not edit or delete the original discussion. A page with a trap network requires additional prepress work and cannot receive new notes here. There is no automatic choice of reading order or tag parent for tagged documents.

## Corrections and removals

A [four-save test](../tools/PdfCheck/test_annex_updates.py) follows Annex H.7 of both editions. Four new notes receive distinct identifiers. Changing the third keeps its object number, name, author and creation date. Removing the first two updates the page's annotation list. The final save appends three notes, using the two eligible numbers at the next generation and one new number. PDF 2.0 also updates the document metadata in that save. Both editions reopen with five accessible revisions. The tests verify each prefix and each effective note list independently with pypdf and check MuPDF opens the document without repair. The matrix includes cross-reference tables, a compressed page with a cross-reference stream, AES-128 and AES-256.

`PdfRevisionEdit.NoteChanges` addresses original positions, independent of the order of requested changes. Exactly one of a replacement string or deletion is required. Check an optional NM identifier before staging any edit. Replace rich content with plain text, or remove a note and its paired popup together. Reject a shared target, a state marker, a retained reply to a deleted note and incompatible annotation flags. The Locked flag allows a text-only edit. LockedContents and ReadOnly prevent content changes. Signed documents must permit the particular annotation change.

The writer checks stored references before retiring objects, retaining a removed object and its dependencies when another owner still needs them. It follows the free list from object zero, avoids same-save reuse, skips numbers protected by existing references and permanently retires generation 65535. It never uses this recycling path for protected history. **Removal only changes the current revision. Earlier text and metadata are still present in the bytes.**

## Preparing the revision

1. Check the original revision chain, permissions and requested changes. Earlier saves may be encrypted. Use the same credentials for checking them. An inconsistent Size, missing trailer, recovered index, unknown version or unverified trailing content prevents a new save. Existing bytes are left untouched. A request without an effective storage change can yield an exact byte copy.
2. Stage all changed and new objects in a single plan. Keep existing generations, unknown data and unaffected objects. Promote a changed compressed dictionary to an ordinary indirect object. A former hybrid supplement remains in the older save. A linearized document no longer has current hints after an append. No new linearization is claimed.
3. For an ordinary edit, synchronize the applicable document information and metadata dates. Keep the earlier permanent identifier and change the revision identifier. Keep the established encryption handler and effective crypt filters. Recompute any required document authentication code over the new revision. For permitted changes on signed documents, avoid unrelated body metadata or timestamp updates.
4. Write the new cross-reference table or stream, new Size, Prev and final offset, then commit the original bytes followed by the staged update. A preparation error or cancellation leaves the destination empty. The caller must supply a writable empty stream, at its beginning if non-seekable. An I/O error during the final writes can leave a partial stream. The viewer publishes a checked copy under a new name after an on-disk flush.

A single update is limited to 128 MiB, the total to 256 MiB, with up to 250,000 additions and a two-million-object numbering bound. Note writes have additional count and text budgets. The writer works in memory. It does not claim support for files beyond these limits. Earlier data, including removed entries and old field values, remains recoverable. This operation is unsuitable for redaction.

## Authorization and signature history

A page rotation needs page assembly permission. Paper changes also require general modification permission. Other operations check their own privileges, even when submitted with an allowed rotation. A denied operation prevents the entire update. An authorization to annotate does not grant permission to copy the discussion text out of the PDF.

The writer does not change general document data in signed inputs. For form fills and annotations it evaluates signed restrictions, covered revisions and changing field locks. It refuses unverifiable signatures or a forbidden history. An earlier certification still matters if someone subsequently removes it. A ByteRange marker triggers inspection of earlier saves. A standalone authentication code and an incidental marker in page stream data can occur in an unsigned document. Only a verified unsigned history releases this guard. This distinction is covered by repeated, encrypted and unencrypted save tests.

* [Form comparisons](../tools/PdfCheck/filled_compare.py) with pyHanko 0.38.2 checked twelve certified documents. Four fills were blocked and eight were accepted. The same run passed 48 comparisons of widget appearances against MuPDF and Poppler.
* [Document MAC checks](../tools/PdfCheck/mac_compare.py) covered AES-CBC and AES-GCM with tables and streams, each with a separate signed branch and two consecutive saves to an authenticated unsigned input. Authentication succeeded in all four cases. The signed branch's pre-existing XrefGap is discussed under [authenticated revisions](pdf.md#recipient-lists-and-authenticated-revisions).
* [Note comparisons](../tools/PdfCheck/note_revision_compare.py) signed twelve new examples with pyHanko. The matrix covers both editions, two index forms and all three DocMDP levels. All eight attempts at levels 1 and 2 were blocked. For the four permitted at level 3, MuPDF found the note and signature widget. pyHanko independently confirmed the CMS signature, intact signed bytes and full coverage of the original signed revision. This test is offline and makes no trust decision for actual signers.

**A later annotation can trigger a warning in another reader.** Both editions allow creation of annotations under DocMDP permission 3 (12.8.2.2). FreeSlate recorded precisely one Annots.Create in each of the four cases. pyHanko 0.38.2 explicitly warns in StandardDiffPolicy that it lacks support for this level. It classified all four later changes as suspicious, reporting unexplained references including the page and annotation objects. This is a difference in the modification verdict. It must not be counted as agreement on the permission decision. The viewer warns before saving a note on a signed document.

## Scale and compatibility checks

The [mixed update fixtures](../tools/PdfCheck/test_incremental_copy.py) compare the actual bytes, xref targets, pypdf's strict interpretation, MuPDF's page sizes and pixels, and FreeSlate's reopened document. Cases include shifted boxes, rotation, scaling, alternate optional content, RGB page colours, localized XMP, creation dates, field appearances, portfolios with unchanged member bytes, hybrid and stream indexes, linearized input, cancelled writes and stale or damaged history. One synthetic unembedded Helvetica widget can acquire a font substitution warning the first time a visible value is painted. The tests identify that warning specifically.

[Note tests](../tools/PdfCheck/test_note_revision.py) check Unicode text, normalized line breaks, the shared normal appearance, encrypted content, repeated review history, independent marked and review states, invalid ownership and combined transactions. Two sets of authentication tests cover protected and unsigned histories. A one-based page number and a zero-based annotation index in that page's original array are deliberately distinct.

[Large revision comparison](../tools/PdfCheck/large_revision_compare.py) created a 65,536-page document for each edition. It checked the source hash and exact original byte prefix. Each page had a private value containing tokens such as endobj. All page geometries were checked on reopening. There were 1,025 pixel checks per edition.

| Edition | New index | Source bytes | Appended bytes | Offsets checked | Nonzero generations |
|---|---|---:|---:|---:|---:|
| 1.7 | Table | 42,088,060 | 43,483,880 | 65,539 | 1,772 |
| 2.0 | Stream | 40,998,007 | 42,631,828 | 65,539 | 1,772 |

The incremental table lists the updated subset. pypdf emits a diagnostic when the first changed subsection starts above zero. The test independently checked each address against its object header. MuPDF opened both outputs without repair.

A separate [rotation comparison](../tools/PdfCheck/rotation_roundtrip.py) accepted 64 of 65 inputs. All 129 pages agreed with MuPDF's rotation at 72 dpi. Poppler checked the page counts and first angles. The file with leading bytes and relative offsets was refused before writing. The reader regression used the same 6,512 files as the [corpus report](pdf-conformance.md).

## Catalog version and extension updates

Changing the catalog can affect how an existing page is interpreted. The [version writer](../src/FreeSlate/Pdf/VersionRevision.cs) stages all updates in the same object plan. It allows a new effective version of 1.4, 1.5, 1.6, 1.7 or 2.0, subject to the supported input version and change permissions. A lower version is rejected. An unchanged version by itself adds no save. `ExtensionUpdates` replaces a prefix's complete declaration while retaining other prefixes. The [examples](../tools/PdfCheck/test_version_revision.py) combine a raised version with a new page scale and metadata, exercise PDF 2.0 arrays and check authorization on protected sources.

A version or extension change triggers a fresh parse of the candidate before output. `WriteCheckedIncrementalCopy` requests that check for other edits too and returns its report. An unverified developer extension is retained as a limitation. An invalid declaration, unavailable credential or other failed validation prevents writing the candidate. A structurally accepted declaration provides no assurance about the operation of an external extension. Both input and candidate can be resident in memory during the check.

## New object streams

With `CompressObjects` enabled, eligible new dictionaries, arrays and byte strings use fresh generation-zero numbers. The [writer](../src/FreeSlate/Pdf/ObjectStreamWriter.cs) groups up to 100 members and up to 1 MiB of member data before the header. Each further group extends the previous one. Larger objects remain loose. Existing, reused and signed objects, the catalog and stream objects stay independently addressable. This option needs PDF 1.5 or later. A new cross-reference stream can follow an ordinary table via Prev.

The [object writer checks](../tools/PdfCheck/test_object_writing.py) parse all directory entries in initial files of 1, 100 and 202 pages in each edition. They compare every page with MuPDF, add annotations to sources with both directory representations, then reopen a later rotation. For AES-128 and AES-256 inputs the object stream is encrypted once. Both pypdf and MuPDF recover the original annotation text and the cross-reference stream remains readable.

## Desktop round trip

The Avalonia headless session exercised the same document options, storage path and reload commands used by the viewer, with temporary destinations in place of the system picker. All 150 checks passed. The revision-specific controls selected an absolute rotation and new title, preserved one outline and twelve links, placed a note on a rotated page, reloaded it and appended an author's review on a third save. They checked five placements at all four rotations and refused a page switch with a stale reply target. On certified documents the form suppressed comment entry for permission 2 and showed both the editor and compatibility warning for permission 3. Reopening the signed copy confirmed the prior integrity and the permitted annotation addition.

## Reproduction

Build the release PdfCheck and PdfViewerCheck projects. Use the oracle environment for pyHanko and provide Poppler on PATH. The large comparison needs enough memory and temporary storage for two multi-megabyte PDFs and the independent parsers.

```sh
python -B -m unittest discover -s tools/PdfCheck -p test_incremental_copy.py -v
python -B -m unittest discover -s tools/PdfCheck -p test_note_revision.py -v
python -B -m unittest discover -s tools/PdfCheck -p test_annex_updates.py -v
python -B tools/PdfCheck/large_revision_compare.py --pages 65536 --padding 512 --out artifacts/pdf/revision-size.json
python -B tools/PdfCheck/filled_compare.py --out artifacts/pdf/revision-fill.json
python -B tools/PdfCheck/mac_compare.py --out artifacts/pdf/revision-mac.json
python -B tools/PdfCheck/note_revision_compare.py --out artifacts/pdf/revision-notes.json
python -B tools/PdfCheck/viewer_fixtures.py artifacts/pdf/interactive
dotnet tools/PdfViewerCheck/bin/Release/net10.0/PdfViewerCheck.dll artifacts/pdf/interactive
```

## Direct annotations in an older revision

[Inline note tests](../tools/PdfCheck/test_inline_note_review.py) begin with a nonconforming Annots array containing a direct link and a direct text note. A reply and a change to the same note in one unsigned update use exactly one new target. Both new replies point to it, and all four surviving annotations are indirect. The link still reaches the original page. Deletion without a reply keeps that link. Simultaneous deletion of a new reply target fails before a file is created. The earlier revision remains available with its original diagnostics. Signed content still requires unambiguous original references.

## Grouped comment edits

The [group revision tests](../tools/PdfCheck/test_comment_units.py) check selection through a secondary annotation and save by the identity of the original selection. Shared text and dates belong to the primary member. Replies and state changes address that member. Conflicting edits to the same primary are rejected before serialization. Deleting a text group removes its related members and popup only when their flags and any remaining replies allow it.

LockedContents prevents text edits. Locked prevents deletion. ReadOnly prevents both. The tests exercise each flag on different members, preserve independent notes and check the new revision through a separate PDF reader. Original bytes remain in every incremental copy. Use the independent [redaction operation](pdf-annotation-results.md#applying-redactions) for marked content removal.
