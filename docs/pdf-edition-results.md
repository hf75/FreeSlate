# PDF versions and extensions

This review covers the FreeSlate reader, file checks and save restrictions for ISO 32000-1 clause 6, ISO 32000-2 clause 5, 7.5, 7.7, 7.12 and Annexes E and I. The local PDF 2.0 text includes Errata Collection 3. Use the [chapter register](pdf-chapters.md) for individual examples.

## Choosing an edition

The published sequence supported here is 1.0 through 1.7 and 2.0. Since 1.4 a catalog declaration can raise the version. An older declaration never lowers it. An update that uses features available at the same version preserves the header and catalog. The [compatibility tests](../tools/PdfCheck/test_version_compatibility.py) read each version and reopen four rotations across higher and lower catalog declarations.

Annex I also covers future files. The reader tries the supported parts and reports a separate `VersionCompatibility` result for unknown declarations. Incremental writing refuses those inputs before writing any prefix. Tests include 1.9, 2.1, 3.0, 10.0, 2.01 and nonnumeric versions in both locations. Strict file checks still flag an unsupported header or catalog. This does not predict the syntax of a future edition. The headless viewer run passed 126 checks, including successful page presentation with a visible warning for a future file, warning about an unmet requirement under the presentation limit, and clearing those warnings on the next file.

## Finding a use

FreeSlate's strict version check reports a `FeatureVersion` for a known core feature used too early. These diagnostics implement the product's compatibility policy. Introduction notes, including the informative version history of PDF 2.0, alone cannot decide every profile or the conformance of a file. Where a recognized profile or extension could apply, `VersionExtension` records a limitation. An unrelated extension or one with an insufficient level does not turn off other checks.

The [graph walk](../src/FreeSlate/Pdf/EditionTraversal.cs) follows typed links from the effective trailer. It distinguishes dictionary and stream roles, array positions, selectors for actions, annotations, fields, fonts, filter parameters, images and patterns, and the values in name and number trees. It follows resources inside appearances, form XObjects and patterns. A private entry with a familiar spelling or an obsolete object does not select a role. A shared dictionary is inspected once per role. `VersionRolesExamined` and `VersionEntriesExamined` measure coverage of a specific input. The linked walk has separate ceilings of 16 million visits and one million object and role pairs. A limit is reported as incomplete inspection. Actual content operations have their own checks.

The [offline generator](../tools/PdfCheck/generate_editions.py) verifies the pinned [Arlington PDF Model](https://github.com/pdf-association/arlington-pdf-model) XML before extracting version metadata and links. The map contains 613 roles, 3,983 entries, 4,171 links, 3,728 core thresholds, 647 profile conditions, 385 deprecation entries and 57 deprecated values. These categories overlap. This is a typed subset of the grammar. No expression from the XML is evaluated as executable code. Complicated conditional introductions, ambiguous subtypes and unrecognized extensions may need separate checks. The model's NeedsRendering threshold is corrected to 1.7. The Web Capture keys and page ID include EC3 issues 672 and 619.

`DeprecatedFeatures` reports the role, key, optional standard value, first known object and page, applicable version and frequency. These observations consume no error slots. The [paired controls](../tools/PdfCheck/test_linked_editions.py) include a blend mode, a shared resource, viewer preferences, AcroForm flags, Web Capture names, application-private data and an Adobe extension that applies to only one of two later features.

## Names and operations

1. `PdfDeveloperExtension.Registration` checks an exact decoded four-byte prefix against the [public list](https://github.com/adobe/pdf-names-list). The [comparison](../tools/PdfCheck/name_registry.py) re-read both CSV and workbook sources. All 110 names and two controls in each edition retained the expected status and order through both inspection and validation. Unlisted older names stay unverified. No file names, declarations or URLs are sent externally.
2. `DeveloperNames` groups candidate developer keys and type selectors by prefix and location. The reader recognizes the private XX namespace, the 1.7 underscore form, and the 2.0 underscore or colon form. It respects open dictionaries and the scope of developer keys, including EC3 issues 229 and 340. A private trailer key is an error. At most 2,048 groups are kept. Extra observations are counted in `DeveloperNamesOmitted`. This cannot establish a publisher's identity, authorize public use of private names or recognize every first-class name.
3. `MatchesKnownDeclaration` compares the actual fields against the four supplied ISO technical specifications. An extension level is scoped to its prefix and base version. An array may describe several extensions. The order of an array alone does not establish a history of extension revisions.
4. `ExtensionChecks` reports the [operations reached](../tools/PdfCheck/test_extension_use.py) during validation. An observed operation with no declaration has a null ordinal. Status distinguishes unknown semantics, no observed use, checked parameters, successful operations, failed operations and incomplete verification. Counts are by operation. Multiple declarations for the same ISO level refer to the same observations.

| Specification | Evidence | Control |
|---|---|---|
| ISO/TS 32001 | Seed parameters and actual digest computations | A SHA3-384 seed alone has zero verified signatures |
| ISO/TS 32002 | Signature algorithm and curve verification | A damaged content digest prevents later curve verification. A separate valid operation with a missing declaration retains its evidence |
| ISO/TS 32003 | Authenticated AES-GCM payloads | Corruption and conflicting nonces remain separate from declaration matching |
| ISO/TS 32004 | Document authentication code verification | Damaged inputs and declaration mismatches are assessed separately |

A failed open can prevent any observation. Validation does not equate cryptographic success with certificate trust, a signer's identity or verification of a whole document. See the [security checks](pdf-signature-results.md).

## Independent comparisons

The [comparison program](../tools/PdfCheck/edition_compare.py) uses pypdf 6.13.2 and PyMuPDF 1.28.2 for independent structural checks. Its threshold expectations are explicit in the fixture table. Across 32 keys and twelve header and catalog combinations per key, all 384 cases matched. There were 152 uses before introduction, 232 at or after introduction and nine advisory controls.

In the 6,512-file comparison against the preceding file-structure build, 10,175,031 linked entries were inspected. Fifteen files had deprecations. MuPDF confirmed the edition and object key for each of 285 additional findings across 54 files. The keys were FontWeight (125), FontFamily (79), FontStretch (79), Lang (1) and Thumb (1). No outcome changed and 6,491 inspections completed. None of these files exercised the extension-use records or developer-name classification. The dedicated synthetic and cryptographic controls are essential.

Run after building the release CLI. The first two commands use the locally pinned public reference files.

```powershell
python -B tools/PdfCheck/generate_editions.py --check
python -B tools/PdfCheck/name_registry.py --check-sources --verify-reader --lookup ISO_
python -B tools/PdfCheck/edition_compare.py --out artifacts/pdf/version-samples.json
```

To repeat the corpus comparison, add `--corpus artifacts/pdf/editions --baseline artifacts/pdf/tree` with the corresponding generated, external and specification JSONL files.

## Direct declarations and release order

`test_extension_order.py` supplements the catalog and extension cases with signed levels outside Int32. `ExtensionLevel` exposes the regular integer. For larger values `WideExtensionLevel` stores the exact signed decimal string instead. Writers accept one representation. The same value is checked against pypdf after an incremental save. An integral real lexeme remains an invalid level. Numbers must be finite under the parser's existing numeric bounds.

EC3 issues 403 and 732 cover extension owners and URLs. The reader checks direct structures, excludes AF and Metadata on declaration owners, requires a valid documentation URL and advises about exact reuse by distinct extensions. It does not expose URLs in the diagnostics. In the protected revision test, the writer rejects an upgrade with incompatible permission bits. For the valid source, pypdf recovers the revision and URL after authorized decryption. Their plaintext is absent from the saved file.

`PdfDeveloperRegistry.CheckReleaseOrder(publications, edition)` checks an explicitly supplied publication chronology. Each comparison uses the preceding publication with the same prefix and BaseVersion. An equal or decreasing extension level is a requirement failure in PDF 1.7 and advice under PDF 2.0 issue 239. The API returns one-based ordinal pairs. Array order and save order do not establish an external release history. The equivalent CLI command `PdfCheck extension-order 2.0` consumes a JSON array with the fields of `PdfDeveloperExtension` on standard input. No URL or registry requests are made.

```powershell
python -B -m unittest discover -s tools/PdfCheck -p test_extension_order.py
```
