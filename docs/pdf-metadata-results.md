# PDF metadata comparisons

## Sources and selection

The tests use ISO 32000-1 clauses 7.9.4 and 14.3–14.5 and ISO 32000-2 with EC3, including the UTF-8 clarification in issue 296 and the page-piece key correction in issue 69. Source copies remain local. The XMP grammar and value checks use the [Adobe data types](https://developer.adobe.com/xmp/docs/xmp-namespaces/xmp-data-types/), [Dublin Core](https://developer.adobe.com/xmp/docs/xmp-namespaces/dc/), [basic](https://developer.adobe.com/xmp/docs/xmp-namespaces/xmp/), [PDF](https://developer.adobe.com/xmp/docs/xmp-namespaces/pdf/), [media management](https://developer.adobe.com/xmp/docs/xmp-namespaces/xmp-mm/) and [resource event](https://developer.adobe.com/xmp/docs/xmp-namespaces/xmp-data-types/resource-event/) descriptions. The optional scan markers follow the [XMP packet format](https://printtechnologies.org/standards/files/xmp-specification-sep05.pdf#page=32).

* `MetadataChoices` compares title, author, subject, keywords, creation tool, producer, creation date, modification date and trapping status. Both values and the reason for selecting a source remain available. A mismatch alone is a warning. Different source values can be a result of a previous edit by a processor that knew only one representation.
* In 1.7, a comparable XMP MetadataDate at or after the Info ModDate gives XMP priority. A later Info ModDate gives Info priority. For missing or incomparable timestamps the local policy uses nonempty Info text first. In 2.0 the reader prefers the mapped XMP value. An absent XMP zone stays unknown. PDF dates use the default GMT offset. Comparison retains fractional seconds beyond the resolution of a .NET clock.
* `DocumentXmp` and `ReadXmp(index)` preserve the RDF subject, expanded names, alternatives, ordered and unordered lists, typed URI values, structures, qualifiers and event history. Only top-level properties of one subject enter the document view. The checker distinguishes malformed XML, invalid XMP grammar, schema errors, advisory legacy shapes and processing limits. Application-specific schemas remain available for the application to interpret.
* `MetadataSources` lists the owners of reachable packets. An indirect component has its own number. A direct dictionary uses its containing indirect object and a slash-separated path with JSON Pointer escaping. A shared component has a first page context. Each association with a separate owner is retained. The validator also checks indexed, disconnected streams of type Metadata. It decodes a shared packet once. This inventory does not infer a resource from its visible name.
* `PagePieces` reports the owner, application, optional private value type, modification dates and a nullable equality test. No relative age is inferred. Application payloads remain opaque. Dates in the page, form and document have different owners.
* Extraction permission applies to protected packet data. The document's EncryptMetadata exemption applies to its catalog packet. An explicit stream filter has priority. The code never opens an external stream, URI or XML entity. Packet inspection limits are 4 MiB, 100,000 XML nodes and attributes and a depth of 64. Validation limits decoded metadata to 32 MiB and 8,192 distinct packets.

## Writing a copy

`WriteMetadataRevision` accepts a `PdfMetadataEdit`. Titles and descriptions update named languages. Authors replace the ordered list. Other editable properties are creator tool, producer, keywords, trapping status and a whole-second creation instant. The API targets PDF 1.4 and later. It requires permission to modify a document and rejects restricted signature histories. It writes one separate revision. Earlier bytes and any sensitive values within them remain recoverable.

Creation times are not reconciled implicitly. An explicit instant is converted to the same whole UTC second in both representations. Both modification timestamps use the same instant. New PDF 2.0 Info dictionaries receive only dates. Existing mirrors are kept in step with explicit edits. A qualified literal retains its other fields. Shared component metadata is detached before a catalog update. An existing history receives a saved event with the new instance identifier. Explicit metadata edits can also initialize a history. A 1.7 page-only edit leaves the earlier metadata stamp in place when moving it forward would make stale text authoritative.

Malformed or ambiguous values, duplicate languages and fractional creation instants are refused before output begins. The XML serialization may change prefixes, whitespace and packet padding. Newly written clear packets in encrypted files use an explicit Identity crypt filter. This also addresses a compatibility issue observed when MuPDF attempted AES decryption on an input with only EncryptMetadata set to false.

## Evidence

`test_xmp_resources.py`, `test_xmp_revision.py`, `test_pdf_metadata.py` and `test_pdf_strings.py` exercise the public graph, stream, file information and revision APIs. The encrypted tests include a clear catalog with a protected component, independent crypt overrides, and both fresh and existing packets. The saved files are reopened in FreeSlate and PyMuPDF.

`xmp_compare.py` uses only generated packets. It varies edition, subject, qualifier serialization, compact structures and prefixes. For each of 32 sources and its updated copy it compares the decoded bytes with MuPDF and checks graph isomorphism against RDFLib, including blank nodes and ordered membership. All 64 packet digests and graphs agreed across 2,320 RDF triples. The references were PyMuPDF 1.28.2 and RDFLib 7.6.0. Neither is needed by the PDF reader.

`xmp_audit.py` checks the local reference inventory against MuPDF and Python's XML and date parsers. All 99 metadata and page-piece findings were reproduced. In three reference PDFs, 84 pages contained PieceInfo and lacked the required page modification date. The outcomes and numbers of inspected pages for the 6,512-file comparison remained unchanged. Two malformed XML streams were already known. The 13 additional warnings covered seven different modification times, one differing author, three older metadata timestamps, one author list encoded as a bag and one unstructured resource reference. No document text, private fields or timestamps are copied into the comparison report.

```powershell
$env:PYTHONPATH = (Resolve-Path artifacts/pdf/oracle/rdf).Path
python -B tools/PdfCheck/xmp_compare.py --out artifacts/pdf/packet-xmp.json
python -B tools/PdfCheck/xmp_audit.py artifacts/pdf/packet-spec.jsonl --out artifacts/pdf/packet-xmp-audit.json
```

The results concern these PDF and XMP operations. The checker does not judge authorship, correctness of descriptions, third-party vocabularies, external identifiers or the authenticity of a claimed document history.

## String and date checks

[Text value tests](../tools/PdfCheck/test_text_values.py) read the actual annotation bytes through pypdf and the displayed text through the comment API. Examples include the per-mille byte, the Cyrillic word in issue 96, a supplementary character, a language change and a line break. The [writer](../src/FreeSlate/Pdf/TextWriting.cs) refuses ambiguous leading signatures in explicitly requested PDFDocEncoding and rejects an unrepresentable character before publication. The two-letter codes use the local language registry including its historic and reserved entries. This checks registry membership, not the language of the prose. An unknown but well-formed marker yields an empty language and a validation finding. The limit is 65,536 markers per text value.

Both trailer identifier spellings preserve a complete 256-byte sequence. A signature with ByteRange has a narrower requirement. The tests distinguish a literal Contents token from a hexadecimal token carrying a malformed container.

Calendar components are checked before the offset. The normative field order requires preceding fields, while the example in both editions omits seconds. The reader accepts this example with DateSeconds advice. It accepts a final apostrophe after the zone minutes with DateFinalApostrophe advice. Edited collection dates include seconds before the zone and omit that final apostrophe. A zero offset is written as Z. Dates without a zone retain the original precision and compare with offset zero in PDF. The corresponding XMP zone remains unknown.
