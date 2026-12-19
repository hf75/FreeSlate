# Stored forms and XFA validation

This review on 18 December 2026 covers the local file checker for ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. It includes a writer check for changed rich text fields. See the [interactive editing checks](pdf-form-results.md) for user input, local actions, rendering, data exchange and protected saves.

## Fields before any edits

The diagnostic reader walks the original page annotations and the form tree separately. It checks both directions of widget ownership, references to parents, repeated children, field-only and widget-only child lists, and the merged representation. It builds qualified names after decoding partial names. Named terminals with the same path must agree on field type, current value and default, including inherited data, text streams and arrays. Missing names do not collapse unrelated root controls into one field.

| Input | Check |
|---|---|
| AcroForm and field flags | Require a valid Fields array. Check the default resource dictionary, SigFlags, NeedAppearances, field flags and edition-specific exceptions. A declared extension with unknown field semantics can limit the result. |
| Variable text | Inspect each distinct DA program, including overridden defaults, inside the text object context. The same operator tables handle graphics state, text, marked content, spaces, patterns and compatibility sections as for [page programs](pdf-content-results.md). The check is passive and separate from page operator counts. Verify font selection against DR, effective selection after restores, matrix count, quadding, comb restrictions, single-line content and length in Unicode scalars. A CRLF pair counts as one break. An explicit MaxLen of zero accepts only an empty string, while an omitted limit imposes no field-specific bound. |
| Widgets | Check highlight mode, rotation, border and background components, ordinary and rollover captions, form icon references, alignment, scaling and caption positions. A PDF 2.0 visible widget without a normal appearance triggers a NeedAppearances check. Setting the flag does not waive the separate PDF 2.0 appearance requirement. |
| Buttons | Check named on states, correspondence with stored V, option slots, exclusivity, required selections and RadiosInUnison. An Off appearance can be absent. EC3 issues 170 and 386 distinguish optional off streams and the removed restriction on push-button values. |
| Choice fields | Check option pairs, export and display strings, controlled editing, selected indices and TI. For MultiSelect with an array value, Table 231 requires I in PDF 1.7. [EC3 issue 468](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) requires it in PDF 2.0 when distinct labels have the same export value. A parent I or TI does not supply these entries on the child. These two entries lack the inheritable designation in Tables 231 and 234. This differs from the flags on the pinned Arlington model. The current value wins over stale indices. |
| Calculations | Require a single CO entry for each actual calculation field. A standalone widget cannot own a calculation. Check the action type and payload through the [trigger checker](pdf-interaction-results.md). Neither ordering nor validation runs a script. |
| Rich text | Parse XML locally, check the declaration envelope for default styles and inline styles, and require RV when a rich text field has a non-null value. PDF 1.7 checks the XHTML body, XFA identification attributes and DS. PDF 2.0 uses the fragment rules in [XFA 3.3 chapter 27](https://pdfa.org/norm-refs/XFA-3_3.pdf). The checker accepts both spellings of the XFA data namespace in the 1.7 table and example. Unsupported markup and event attributes stay inactive. A successful check does not imply full CSS layout support. |

A plain change in a rich field now writes matching escaped XHTML with explicit breaks. The existing default style survives. Replacing the complete value with plain text discards the old run-level markup. The writer derives a missing legacy default alignment from Q and adds the identification attributes. It refuses to introduce a new DS into a protected revision. A reset to a missing value removes both representations. Typed password data are excluded from form revision writes.

[Independent probe](../tools/PdfCheck/form_dictionary_compare.py) with pypdf 6.13.2, MuPDF 1.28.2 and libxml2 2.11.9

* Twelve generated trees contain 768 widget fields, 192 repeated qualified names and 3,072 DA instructions. Both parsers independently verify references. The MuPDF high-level widget reader raises a conversion error on intentionally short colour operands, so the probe reads the annotation index directly and uses pypdf to tokenize each DA.
* All 822 expected object and diagnostic pairs matched. They cover 96 inconsistent identities, 110 absent font resources, 256 repeated matrices and 360 objects with invalid operands. Multiple faults of one category on one object count once.
* For each of 16 source documents the probe wrote two successive revisions. Both readers recovered all 32 values and the revision checks verified the normal appearance references. The XML parser checked 30 text strings and two compressed streams. Each update retained its predecessor as an exact byte prefix. pypdf warns when an incremental xref subsection starts above zero, as recorded in the [revision comparison](pdf-file-results.md).

## Locks and signature constraints

The checker validates lock scope and permissions, the syntax of seed dictionaries, DER certificates, key usage patterns, subject names, certificate policy identifiers, URLs and time stamp requirements. It checks the signed prefix before comparing the actual signature with mandatory constraints. A later change to a list of reasons cannot change the prior decision. Signed values, digest selection, approval versus certification, locking, legal attestation and signature time stamps have separate checks. An algorithm prescribing a digest takes precedence over seed preferences. See EC3 issues 158, 159 and 680.

[Independent seed probe](../tools/PdfCheck/seed_value_compare.py) generated 50 signatures with ephemeral local keys. Each edition had 13 permitted cases and 12 rejected cases. The checker matched the expected result in all cases. pyHanko 0.38.2 agreed on 46. Two cases differed in each edition.

| Condition | Reader difference | Independent observation |
|---|---|---|
| Mandatory digest set with SHA512 followed by SHA256 | The reference path kept the leading PDF name slash when comparing with the lowercase CMS digest. It rejected a permitted SHA256 signature. | pypdf read both allowed names. asn1crypto decoded SHA256 in the [CMS signer information](https://www.rfc-editor.org/rfc/rfc5652.html#section-5.3). |
| KeyUsage requiring only that digitalSignature be clear | The reference path accepted a negative-only mask. FreeSlate rejected the signer. | cryptography read the asserted bit in the embedded certificate following the [X.509 bit order](https://www.rfc-editor.org/rfc/rfc5280.html#section-4.2.1.3). |

The direct checks covered eight cases including controls. A matching [time stamp imprint](https://www.rfc-editor.org/rfc/rfc3161.html) is checked separately from a trust decision. The presence of revocation data cannot establish the validity of the issuing chain. Private policy documents, enrollment behaviour and the software used to draw an appearance cannot always be established from a signed revision. Such checks report a limitation. No network request, automatic trust, enrollment or signing is performed. See [signature verification](pdf-signature-results.md) for the separate offline trust API.

## XDP packet and instance checks

The [packet checker](../src/FreeSlate/Pdf/XfaPacketValidation.cs) reads only local streams. In an array it checks both the decoded concatenation and the original boundaries by inserting temporary XML processing instructions in a separate buffer using the document encoding. A boundary must separate whole direct children of the XDP root. The temporary instructions never enter the source or a saved revision. The check distinguishes an invalid packet, a private packet without a known schema and an exhausted processing limit. The report records counts without disclosing data, identifiers or script text.

[Packet vocabulary](../catalog/format/pdf/xfa.tsv) contains local element, attribute, occurrence and choice declarations with page locators in [XFA 3.3](https://pdfa.org/norm-refs/XFA-3_3.pdf). The [comparison program](../tools/PdfCheck/xfa_schema_compare.py) exercised every one of the 308 productions in each PDF edition. The inventory includes 1,133 attribute declarations, 677 parent-child relations and four exclusive child sets. Exercising an element is a reachability check. Attribute contents can still require a host, locale, service or script.

| Packet | Reachable productions per edition | Direct child counts matching the [pinned PDF.js sources](https://github.com/mozilla/pdf.js/tree/79cabe3657648676ceaeb76d3677fd1abff73e77/src/core/xfa) |
|---|---:|---:|
| template | 113 | 445 / 445 |
| config | 140 | 173 / 176 |
| localeSet | 24 | 23 / 23 |
| connectionSet | 12 | 12 / 12 |
| sourceSet | 19 | No independent definition in this comparison |

The comparison reads the pinned files as text and checks their hashes. It executes no downloaded JavaScript. For configuration it found 138 common names. The local spelling of versionControl follows page 936. The reference constructor uses VersionControl. The vocabulary includes accessibleContent on page 1352. For agent/common the local limit follows the explicit configuration production on page 889, with host-specific behaviour outside the generic model on page 1267. For xdc/uri and xdc/xsl it uses the single optional entry on pages 1295 and 1502. The reference allows repeated entries in all three cases.

The [data description checker](../src/FreeSlate/Pdf/XfaDataDescription.cs) resolves element and attribute names with their namespaces. It checks required attributes, occurrence bounds, sequence, unordered and alternative groups, nullable repetitions, primary keys and forward and inverse associations locally. For the common subset, independently declared W3C XML Schema 1.0 models and lxml 6.0.2 with libxml2 2.11.9 agreed on all 240 decisions in the two editions.

| Content model | Accepted | Rejected |
|---|---:|---:|
| Ordered | 4 | 76 |
| Unordered | 16 | 64 |
| Choice | 8 | 72 |

Bounds include 16 MiB of XML, nesting depth 64, 250,000 scanned nodes and attributes, 512 attributes per element, one million schema work steps and 32 million key characters. The form walker has its own bounds of two million steps, about 250,000 dictionaries, depth 96 and 32 million text units. Inline rich XML has separate length, depth and node limits. The checker uses the original PDF pages even when the viewer can build a dynamic XFA layout. It does not retrieve schemas, materialize external prototypes, dispatch events or infer script outcomes. Supplemental instance schemas, host-specific validation, unknown packet vocabularies, unavailable evidence and exceeded bounds remain explicit limits.

## Reproduction

Run the standard [regression and corpus checks](pdf-conformance.md) plus the following probes with a built PdfCheck. The seed probe needs the optional pyHanko environment. For the PDF.js comparison provide the four hash-checked files in the local sources directory. Omitting that option still exercises grammar reachability and instance models.

```powershell
python -B tools/PdfCheck/form_dictionary_compare.py --out artifacts/pdf/fields-report.json
python -B tools/PdfCheck/xfa_schema_compare.py --sources artifacts/pdf/sources --out artifacts/pdf/vocabulary.json
$env:PYTHONPATH='artifacts/pdf/oracle/lib'
python -B tools/PdfCheck/seed_value_compare.py --out artifacts/pdf/seed-report.json
```

The comparison with the preceding [content validation](pdf-content-results.md) build covered the same 6,512 files and 26,924 examined pages. All 6,491 previously complete inspections remained complete. No issue code or result category changed. Most of the new form branches require synthetic fixtures. A stable corpus count alone is insufficient to test them.
