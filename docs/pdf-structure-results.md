# PDF logical structure and accessible text

## Scope

ISO 32000-1, 14.6–14.9 and ISO 32000-2 (EC3), 14.6–14.9 and Annex L, for a reader and file checker. The compiler builds a local hierarchy from the structure tree, resolves the declared namespace and role mappings, distinguishes an accepted type from a circular alias, and preserves references to other elements. Class and direct attributes retain their owner, namespace and revision. The reverse indices cover element IDs, object owners and marked content in a specific page or form. The content pass verifies the actual invocations independently from the declaration.

For PDF 2.0 the base checks use the [corrected Annex L relationships](https://pdf-issues.pdfa.org/32000-2-2020/clauseAnnexL.html), including the entries for P with Table and WP with Figure. The separate [hierarchical inclusion specification](https://pdfa.org/resource/iso-ts-32005-hierarchical-inclusion-rules/) applies when a document declares it and uses the applicable namespaces. The all-legacy case is excluded. Context matters for transparent wrappers, logical documents, headings, nested parts, captions, annotations, ruby and warichu.

The reader distinguishes painted text, logical text and text intended for an assistive client. `PdfDocument.AccessibilityContent` checks accessibility permission and returns UTF-16 ranges for language changes and phonetic hints. It offers expansion of abbreviations. Structure language takes precedence over a language entry on the same marked-content identifier. Spans without an identifier and inline changes within a Unicode text string can override it. The PDF 2.0 structured path excludes unreferenced artifacts. See also [text extraction](pdf-font-results.md).

## Verification

Run the scripts from the repository root with `PDFCHECK_DLL` pointing to the release binary. The local copies of the reference publications stay outside version control.

* `tools/PdfCheck/inclusion_compare.py` reads the table cells from the local EC3 and ISO/TS 32005 publications independently of the C# rules. It checks consistency of the child and parent lists, then constructs a PDF per case. The base set covered 1,722 parent and child pairs including content, 31 inline cases and 24 repeated-child cases. The additional profile covered 2,756 pairs, 39 inline cases and 30 repeated-child cases. All 4,602 decisions agreed. Nested context is exercised in the unit fixtures separately.
* `tools/PdfCheck/tagged_compare.py` compares the order of the hierarchy and associations with a separate walk in pypdf 6.13.2. It covered 19 suitable reference files and two generated documents. One further tagged document had copy restrictions and was excluded. The comparison matched 557,875 elements, 500,031 marked sequences, 41,047 object references, 106 IDs and 539,781 resolved reverse references. Twelve further parent entries pointed outside their document's hierarchy. FreeSlate reports these as errors. The generated pair exercises shuffled page content and logical replacements with independently constructed expected text on 48 pages per edition. All 96 page digests matched.
* In the 6,512-file comparison the outcome counts remained unchanged. The new grouping diagnostic appears in 3,283 files. It reports direct marked content on a PDF 1.7 grouping role such as NonStruct, once per offending role with the occurrence count. Additional diagnostics include unattached content, missing mappings, defective language tags and role or root errors. Existing malformed source files were left intact.

These checks concern the encoded relationships and the data supplied to clients. An author must still judge whether a figure description is meaningful, whether a heading describes its material and whether the authored order makes sense. No screen reader, speech engine or PDF/UA certification is assumed. The checker bounds recursive structures and reports incomplete inspection when a limit prevents a decision.

## Non-interactive forms

The [printed field reader](../src/FreeSlate/Pdf/PrintFields.cs) recognises Form structure elements after role mapping. It keeps attributes from different owners and namespaces separate, resolves class attributes before direct attributes and excludes inherited field definitions. Table 348 of PDF 1.7 and Table 383 of PDF 2.0 describe these attributes. For PDF 2.0 the reader also accepts list boxes and records the lower-case state key as deprecated. Role and state are PDF names. A description is a PDF text string. The default check state is off.

[The paired fixtures](../tools/PdfCheck/test_print_fields.py) include a tick made only of paths, a printed value, a radio button, supplementary Unicode, class and local values, owner separation, and illegal names, types and locations. A state or alternate label remains available without adding it to the page's extracted text. The one-based page index and the read-only ranges on each page require assistive extraction permission. The [viewer check](../tools/PdfViewerCheck/PrintFields.cs) follows the displayed list back to the page.

## Content and procedure sets

`PdfDocument.MarkedContent(page)` and `PdfCheck marked-content file.pdf 1` describe each point and each sequence, including uses without properties. An opening position, closing position and parent operator index belong to one program invocation. An invoked form counts as an object in its caller. The form's own program starts a separate sequence stack and inherits the calling text mode. The counts measure painting and text-showing instructions, independent of how many pixels they cover. A point has no closing position.

In Part 1 a sequence with clips and no visible objects is a marked clipping sequence. The reader reports both the number of enclosed clips and the number that belong to the sequence. A clipping-only child belongs to a clipping parent. Empty and invisible children remain members even in mixed parents. Saving or restoring the graphics state inside a marked clipping sequence produces `content.marked.clipState`. Part 2 removes that special membership rule and checks graphics state nesting separately.

`test_program_marks.py` combines these cases with inline property lists and the old procedure sets. An indirect value in a composite operand produces `content.indirect`. A named property resource can contain references. A linked ProcSet must hold predefined names. Its accuracy has no bearing on the screen renderer. Together with `test_association_marks.py` and `test_content_validation.py`, 37 tests passed.

## Structure properties

`PdfStructureElement.Revision` describes the owning element. `AttributeClasses` preserves class references and revisions, including empty classes. On the resulting attributes, `Current` reports equality with that element's revision. An older revision does not remove a value. Array order, namespace and direct overrides determine the effective value. The validator retains the distinction between an integer and a real with an integral value.

For technical inspection, `Attributes` includes the owner dictionaries' decoded values, including hidden ones. For display, use `UserProperties` on the structure element. The viewer presents this list under **PDF-Optionen → Objektdaten** with a link back to the page. It preserves the authored order, omits hidden properties and prefers the supplied formatted string. A text, boolean or numeric value can supply the default display. More complex values are permitted even when they have no default presentation. A catalog marker is required for user properties, including ones supplied through classes.

`test_attribute_values.py` covers both editions, an unused malformed class, missing class names, explicit revisions, two namespace owners using the same key and local overrides. The six cases and five print field tests passed. The headless viewer also checked formatting, the hidden supplier, the owner selector and the jump to the page.

## Reading order and character properties

Inside a numbered tagged item, a baseline change alone does not split a word. The physical page and the raw marked range retain line breaks for positioning. Logical and assistive text preserve the actual word separators, soft hyphens, hard hyphens and explicit line endings in mapped or replacement strings. The 43 tests in `test_tagged_flow`, `test_extraction`, `test_tagged_reading` and `test_text_areas` also exercise interleaved languages, individually reversed show strings, clipped text and different page and logical orders.

`PdfGlyph.Font` and `PdfGlyph.FontSize` describe the authored typeface and its transformed height in points. `PdfCheck character-properties file.pdf 1` exposes the selectors. Generic family preference follows fixed pitch, script and serif flags. A missing descriptor can be supplied by a standard typeface name. Missing stretch and weight use name suffixes. The em height uses the distance perpendicular to the transformed baseline, so a slant or reflection alone does not increase it. Tests include a subset prefix, an explicit family resource, a rotated baseline and distinct italic and small-cap flags.

Part 1 ordering suspects require the Ordering property and the Suspects document flag. The legacy rule does not apply to Part 2. In both editions an explicit bounding box for a background attached to page edges must cover the visible page. The comparison uses the unrotated crop rectangle in default user coordinates. The six cases in `test_tag_selection` and fourteen in `test_tagged_reading` passed.

## Layout, structure roles and reuse

[StructureStyles](../src/FreeSlate/Pdf/StructureStyle.cs) visits the hierarchy in logical order. With no export format it uses direct standard attributes, class attributes, permitted inheritance and defaults. An optional format owner or namespace URI selects format-specific overrides at the corresponding direct or class priority. Each value can be traced with `Source`. The placement default for a PDF 2.0 figure inside a paragraph differs from a figure directly in a section. A numbered item in the content stream receives implicit inline treatment. The private subtree is omitted from reuse. A NonStruct wrapper leaves the reading of its children intact.

[WritingMode](../src/FreeSlate/Pdf/WritingMode.cs) and [StructureGeometry](../src/FreeSlate/Pdf/StructureGeometry.cs) express before, after, start and end relative to the reference area. [StructureFlow](../src/FreeSlate/Pdf/StructureFlow.cs) places a sequence of measured blocks or an individual line of shaped runs. Its caller supplies intrinsic sizes, chooses line breaks and handles page breaks. Logical dimensions use the reference area's units. The layout model is for reuse of tagged content. Page rendering still follows the actual PDF drawing instructions. The tests cover all eight progression directions, repeated column widths, before and side floats, visible padding, separately computed block spacing, baseline shifts, justification, border suppression, glyph orientation, and cell alignment.

`PdfCheck structure-layout file.pdf [options.json]` accepts `Format`, `Objects`, `Attributes`, `Area`, `Parent` and `Runs`. For example, this measures the two children 8 and 9 of a paragraph at object 7.

```json
{
  "Area": {"Left": 10, "Top": 30, "Width": 200, "Height": 120},
  "Objects": [7, 8, 9],
  "Parent": 7,
  "Runs": [
    {"Object": 8, "Inline": 45, "Block": 12, "FontSize": 10, "Baseline": 9},
    {"Object": 9, "Inline": 32, "Block": 24}
  ]
}
```

[StructureTable](../src/FreeSlate/Pdf/StructureTable.cs) keeps binary header IDs lossless. It resolves row groups and spans before converting logical cell locations to physical positions. Explicit header lists can reference further headers. Supplying an empty list disables implicit lookup. The search skips a header with the opposite scope even if that header has an explicit list of its own (EC3 issue 200). [StructureLists](../src/FreeSlate/Pdf/StructureLists.cs) distinguishes nested hierarchies from lists in the body of an item. Authored labels have priority over generated markers. A caller can supply a language-specific alphabet for systems outside the built-in set.

A structure reference is checked against the actual annotation subtype. In PDF 2.0 distinct links in the same Link element may have different targets. Shape boundaries inside a text object use the resolved role of the MCID. EC3 issue 470 removes the text-object restriction on Formula in PDF 2.0. Issues 72 and 719 require an explicitly named MathML hierarchy beneath Formula. The positive MathML fixture includes that container. Separate negative cases omit the container or misidentify nested namespaces.

## Language selection

[PdfLanguage](../src/FreeSlate/Pdf/PdfLanguage.cs) uses a generated subset of the [IANA language subtag registry](https://www.iana.org/assignments/language-subtag-registry/language-subtag-registry) under the [IANA registry terms](https://www.iana.org/help/licensing-terms). The data file identifies the source, registry date and SHA-256 digest. Use `python -B tools/PdfCheck/language_registry.py path-to-registry --check` to verify generation against the same input. The reader needs no network and no installed locales. The tests pass all 9,907 entries in the seven expanded classes to the engine, building complete tags for scripts, regions and variants.

The checks cover the base registry and private-use syntax, with historical [RFC 3066](https://www.rfc-editor.org/rfc/rfc3066.html) registrations and the [RFC 5646 validity rules](https://www.rfc-editor.org/rfc/rfc5646.html#section-2.2.9). They do not interpret the contents of application-specific extensions. A missing catalog language allows a metadata fallback. An explicitly empty language means unknown. A multi-language text array can include one default anywhere. Text selection first looks for an exact match, then the earliest more specific tag at a hyphen boundary, then the default. Duplicates are diagnosed after decoding, ignoring case.

The second corpus comparison examined 6,512 files without changing any overall outcome. Six had a newly detected catalog language problem, including the spellings `en_GB`, `es-ES_tradnl`, `Language` and `en-UK`. Direct dictionary inspection also confirmed misplaced Width and Height attributes, missing explicit illustration extents, and link elements without annotation object references in the sampled documents.

## Reading the hierarchical examples

[Annex H.8 tests](../tools/PdfCheck/test_annex_examples.py) rebuild a caption and six items in a table of contents and a list. A default-namespace TOC in PDF 2.0 keeps the earlier TOCI, Lbl and Reference roles (EC3 #62). The reader defers a line break after an entry so the next label stays separate. Explicit labels in sibling sublists do not receive a second number. The list tests check the corrected parent links (EC3 #425) by redirecting one link to the caption and expecting a finding.

The PDF 2.0 example encloses four Sub elements in one paragraph in the PDF 2.0 namespace. The tag is inline for layout. For reading, each line stays separate in both logical and assistive text. No trailing separator is added.

## Structure namespace comparison

The unqualified vocabulary in PDF 2.0 still selects the legacy set. An explicit namespace selects its own dictionary, even when the namespace URI denotes that same set. A role mapping can cross from a private vocabulary into either standard vocabulary.

`test_structure_vocabulary.py` checks the complete differences in Annex M alongside the common names, the six legacy heading levels, larger decimal levels including one beyond signed 32-bit range, malformed names, and mapped names. Three tests passed. Each negative probe checks the object number of the vocabulary finding. Parent and child inclusion is checked separately, since a recognized name alone says nothing about whether it belongs under a particular parent.
