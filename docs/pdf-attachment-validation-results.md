# Embedded file validation

ISO 32000-1 clauses 7.11 and 12.3.5 and ISO 32000-2 clauses 7.6.7, 7.11, 12.3.5 and 14.13 are covered by the checks here. The PDF 2.0 cases use Errata Collection 3, including corrections 155, 156, 374, 391, 481, 529 and 568. Related measurements cover [path handling and associations](pdf-attachment-results.md) and [collection editing](pdf-collection-results.md).

## Scope

Read `PdfValidationReport.Attachments` to distinguish individual reference positions from the dictionaries and streams they reach. Positions include simple strings, direct dictionaries, indirect dictionaries and malformed entries. The counts distinguish external references, associated files, RichMedia assets and encrypted payloads. The summary retains the standard relationship names and groups other values under `Custom`. It includes no file paths, tree keys, private relationship names, checksums or document contents.

File discovery follows recognized owners. This includes pronunciation lexicons, namespace schemas, page and catalog profile references, slide show resource trees, sound streams and activation scripts. A slide show can mix file specifications with other resources. A private dictionary with similarly spelled keys does not create an association. Actual uses of an MCAF property remain distinct from its declaration. Both the unpainted Redact replacement and a stored image can supply an AF association.

A primary stream shared by F and UF is counted once for integrity checks. RF pairs count as links even if they refer back to the primary. Conditional checks cover both defined primary streams, also when a specification appears first in an unrelated context. The media subtype is examined after PDF name decoding. The parser applies the [MIME token grammar](https://www.rfc-editor.org/rfc/rfc2045#section-5.1) to the [type and subtype](https://www.rfc-editor.org/rfc/rfc2046#section-2). PDF 2.0 excludes a decoded number sign and all parameters. The 1.7 check recognizes registered developer prefixes in the pinned public list. Newly authored media names use [restricted registration spelling](https://www.rfc-editor.org/rfc/rfc6838#section-4.2) with up to 127 characters per component and the additional PDF 2.0 restriction. These checks do not determine registry ownership or identify a file format by its contents.

An explicit collection schema binds item keys to field definitions. Missing schema information yields a warning. A subitem may provide a display prefix without data. The reader uses UF before F, Desc, the embedded parameter dates and Size, and in PDF 2.0 the encoded Length for CompressedSize. Each copy of a stored value is checked against the source, including a CI shared by different members. Equivalent timestamps with different explicit offsets compare equal. Saving an edited built-in value updates existing redundant entries on a copy, preserving separate prefixes and other subitem keys. Folder metadata uses its own owner.

## Separate document checks

Ordinary validation examines stream structure and applicable integrity metadata. A missing PDF header inside a member does not become an error on the container. MD5 here detects accidental damage only. A matching checksum cannot establish origin, trust or safe handling.

```csharp
using var pdf = PdfDocument.Open(path);
var limits = new PdfEmbeddedDocumentLimits(MaxDepth: 2, MaxFiles: 12, MaxBytes: 16 * 1024 * 1024);
var report = pdf.ValidateEmbeddedDocuments(limits, index: 0, cancellationToken: token);
```

The optional index selects a single top-level attachment. Paths are zero-based local attachment indices. A callback can supply a password or recipient certificate for an exact path. The stream certificate is separate from the recipient used to open the nested file. All certificates remain caller-owned. Never use a document-supplied filename to choose a credential. The default supplies no password or certificate. Export permissions apply at every boundary.

The queue uses breadth-first traversal. The default budget allows one level, 32 candidates and 32 MiB of decoded files. The absolute maxima are eight levels, 128 candidates and 128 MiB. The budget includes generic files probed for a header. It is an admission limit after decoding. Decoding can use the engine's full 128 MiB stream limit and 512 MiB work budget per document. After an overrun no further candidate is admitted. Streams shared by several specifications within a parent are charged once. Separate streams with identical contents are distinct. Explicit PDF media types, PDF filenames and encrypted payload declarations identify PDF candidates. Files with no declared type or a generic binary type are probed unless they are media-only. Other media remain opaque. External paths and URLs are never followed.

Read `Completed` together with `Outcome`. A limit, unavailable data, missing credentials or denied access leaves the inspection incomplete. A candidate with an invalid header or a successfully opened encrypted payload with a contradictory handler yields an error. When a file cannot be opened, its encryption status is unknown. A document can have both violations and incomplete coverage. Built-in checks do not authenticate the content or execute programs.

```powershell
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll embedded-check input.pdf --index 0 --depth 2 --files 12 --bytes 16777216
```

To supply one nested password through the test CLI, set `FREESLATE_PDF_EMBEDDED_PASSWORD` for that process and use `--password-for 0.1` for the second member of the first attachment. The reader does not reuse `FREESLATE_PDF_PASSWORD` for the inner document. Exit codes are 0 for completed checks without errors, 1 for violations, 2 for invalid limits or selection and 3 for incomplete or denied access.

## Measurements on 18 December 2026

[Independent comparison](../tools/PdfCheck/attachment_validation_compare.py) with pypdf 6.13.2, MuPDF 1.28.2, Python zlib and hashlib. The generated inputs cover both editions.

| Input | Observation |
|---|---|
| 16 documents with repeated tree aliases, both primary file streams and related file arrays | 576 uses, 256 specifications, 64 associated specifications, 512 related pairs and 768 distinct streams. The two independent readers agreed on 7,996,892 decoded bytes. |
| 768 sizes, 768 digests and 512 derived values | All 266 expected object-level errors matched. There were 60 wrong sizes, 110 wrong digests and 96 inconsistent collection values. |
| 127 variable bytes per edition in an escaped PDF name | The independent token expression and native reader agreed on 254 cases including 97 rejections. |
| Five generated hierarchies with depth limits from one to five | All 15 passes matched on 140 member occurrences, page counts, versions and admitted bytes. There were 58 occurrences just beyond the requested depth. |
| 6,512 unchanged corpus files | 6,491 completed. No change in outcome or reported error codes, no lost pages. Six file annotations and two directory entries yielded eight streams without the optional EmbeddedFile type. All eight native SHA-256 digests agreed with the two independent readers on 386,566 bytes. All eight declared sizes and checksums matched. |

The corpus contains few embedded files. Dedicated positive and negative inputs exercise the remaining owners, limits, authorization cases, relationship types and copy-on-write edits. No network service, custom security handler or application for the embedded format was launched.

After building PdfCheck run the following from the repository root. Supply the prefix of three current corpus JSONL files or omit the optional corpus argument for synthetic checks only.

```powershell
python -B -m unittest discover -s tools/PdfCheck -p 'test_attachment*.py'
python -B -m unittest discover -s tools/PdfCheck -p 'test_collection*.py'
python -B -m unittest discover -s tools/PdfCheck -p 'test_embedded_documents.py'
python -B tools/PdfCheck/attachment_validation_compare.py --out artifacts/pdf/attachment-checks.json --corpus artifacts/pdf/cells
```
