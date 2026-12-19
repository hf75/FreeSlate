# PDF 2.0 deprecation policies

ISO 32000-2 §3.15 gives general recommendations for processors and writers. More specific provisions can qualify them. A deprecated feature alone is not a syntax error. FreeSlate keeps compatibility behavior for callers of its original APIs and reports recognized occurrences separately in `PdfValidationReport.DeprecatedFeatures`. The two policies below allow applications to narrow that behavior independently.

## Reading

```csharp
using var document = PdfDocument.Open(input, password,
    Pdf20ReadingPolicy.IgnoreSelectedDeprecations);
```

Select `IgnoreSelectedDeprecations` for all the individual suppression flags, or combine a subset with `|`. For example, `IgnoreLegacyFormsAndMedia | IgnoreLegacyPagePreferences` leaves all other settings at their compatibility defaults. Unknown values fail before reading document bytes.

The same policy can be supplied to the file-path overload, `OpenWithCertificate(stream, certificate, policy)` or `OpenWithExternalStreams(stream, inputs, policy, password)`. In the last case a platform-only file specification under `IgnorePlatformFileData` prevents a deferred provider call. The API accepts explicitly bound bytes and never opens a path from the document. Selection uses the effective version, including a catalog upgrade from a 1.7 header. An effective 1.7 document keeps its original behavior. Collection members and embedded reference targets inherit the chosen flags and evaluate their own effective version. Independently opened inputs require their own selection.

### Strict input preflight

```csharp
using var document = PdfDocument.Open(input, password,
    Pdf20ReadingPolicy.RejectKnownDeprecations, cancellationToken);
```

Choose this flag when the application requires checked input before displaying a page or making a document available to a host. A supported version declaration is required. For effective PDF 2.0 the reader checks a private snapshot with independent validation caches before returning a document to the application. This includes the typed object graph, page and appearance programs, unused forms and semantic diagnostics. Diagnostic interpretation runs without dispatching actions or invoking script hosts. An error, recovery, incomplete inspection, unverified extension or recognized deprecation causes refusal. The reader also enables the individual suppression flags. The flag can be passed to the path, certificate and external-stream overloads.

The stream is read once. Both passes use the same private input bytes with separate object caches. Supplied external streams must use fixed byte arrays. A deferred provider can change the program after validation, so this mode declines provider bindings before reading even the header or requesting bytes. Normal PDF 1.7 documents retain their edition rules. If a catalog upgrades the effective version, the PDF 2.0 checks apply.

Checked opens operate on the effective revision. Earlier structural reports must be complete. Opening a historical revision, collection member, reference target or an FDF Differences successor applies the policy again using that input's own effective version. Reading a byte stream for inspection remains a distinct operation. A caller independently opening those bytes must choose the policy for the new document.

The reader retains the mandatory crypt filter Length checked under §7.6.6 and erratum 184. It can select a blend mode from an array under §11.6.3 and map text from Adobe-Korea1 under §9.10.2. The writer continues to reject new blend arrays and retired character collections. The exception covers the array itself. A separate retired name such as Compatible, even inside the array, and the Adobe-Japan2 collection receive no exception. An unknown blend name causes a separate validation error. Compatibility rendering still falls back to the first recognized mode. The [preflight controls](../tools/PdfCheck/test_deprecation_preflight.py) exercise these cases, cancellation, origin and successor versions, malformed data, fixed and mutable sources, protected inputs and nested documents.

### Legacy forms and media

The following settings belong to `IgnoreLegacyFormsAndMedia`.

| Feature | Behavior in this PDF 2.0 profile |
| --- | --- |
| XFA, NeedsRendering and NeedAppearances | Keep stored PDF pages and appearances. Suppress XFA layout, packets, dataset projection, deferred field-value fallback and regeneration requested by NeedAppearances. |
| Sound and Movie annotations | Ignore normal appearances, generated posters and icons during display and print. Exclude the entries from interactive areas, direct activation and playable media. |
| Sound and Movie actions | Block before application approval or payload delivery, including catalog actions and manually addressed annotations. |
| Alternate presentations | Return an empty slideshow list and decline explicit slideshow dispatch before offering its script. |
| 3D stream Resources | Ignore the deprecated tree under EC3 issue 362. A 3D annotation remains available. |
| Current media | Retain Screen renditions, 3D and RichMedia, including Sound instances in a RichMedia configuration. |

The policy leaves original bytes and object identities intact. A physical XFA form remains visible to `HasXfa`, preserving restrictions on signing, page edits and redaction. Annotation inspection can still describe a suppressed entry. The policy does not sanitize a file, erase attachments, remove arbitrary JavaScript or make untrusted content safe. It is separate from the [opt-in XFA regeneration path](pdf-xfa-regeneration.md).

### Additional independent flags

| Flag | Selected behavior |
| --- | --- |
| `IgnoreLegacyDocumentInfo` | Select XMP for document properties. Preserve CreationDate and ModDate from Info when XMP is unavailable or a counterpart date is malformed. Leave the raw dictionary and source comparisons available. An excluded Info-only property has `Selected` set to `None`. |
| `IgnoreLegacyPagePreferences` | Use CropBox for the preferred screen and print boundaries. Keep print scaling, duplex, copies, reading direction and explicit page-box requests. |
| `IgnoreLegacyTransferFunctions` | Ignore the deprecated ExtGState transfer overrides TR and TR2 for display, print and halftone proofs. Preserve HT transfer functions and the independent TR in a soft mask. |
| `IgnorePlatformActionTargets` | Exclude Win, Mac and Unix Launch dictionaries and platform-only file names on ImportData. Preserve portable F and UF entries behind the existing application approval boundary. |
| `IgnorePlatformFileData` | Select embedded data through UF and F. Decline platform-only attachments, related files, media and lexicons, legacy resource forks and dependent stream wrappers. Preserve raw names, aliases and attachment indices. |
| `IgnoreLegacyPrepress` | Omit stored trap appearances and plate groups in display, print and production. Keep the trap status and all original plate metadata. Decline named stored trap states and OPI replacement proofs. Preserve ordinary proxy rendering and caller-supplied trap instructions. |

PDF 1.7 Table 44 permits DOS, Mac and Unix in the embedded file dictionary. PDF 2.0 Table 43 deprecates those file names and restricts embedded file keys to UF and F. The compatibility reader tolerates legacy input. Diagnostics still flag invalid modern embedded file keys. A stream reachable through a current primary or related key remains available under its original permissions. [File selection controls](../tools/PdfCheck/test_deprecation_files.py) cover shared streams, one-use recipient access and nested editions. In a reference preview the embedded target determines which annotation appearances are imported. The host interprets copied graphics resources. A stored reference update retains its own writing rules.

Specific processing instructions take precedence. In particular §11.6.3 still requires selection of the first recognized blend mode in a deprecated array. The processor keeps that behavior in every display profile. Strict preflight first requires an otherwise admissible input. The [profile controls](../tools/PdfCheck/test_deprecation_profile.py) compare single flags, unrelated flags, the combined selection and the 1.7 controls, including current media and soft mask behavior.

## Writing

```csharp
var report = document.WriteCheckedIncrementalCopy(
    Pdf20WritingPolicy.RejectKnownDeprecations, destination,
    new PdfRevisionEdit { TargetVersion = "2.0" },
    password: password, cancellationToken: token);
```

The checked writer builds the candidate in memory and reopens it using the target version. The policy rejects recognized deprecated features from the effective graph and checked content with `InvalidDataException` before writing any destination bytes. The crypt filter dictionary has a narrow exception. Section 7.6.6 and EC3 issue 184 require a Length for the current crypt filters. The report retains that occurrence. The checked writer permits the required value of 32 bytes for password protection and 256 bits for public-key protection. A missing or inconsistent length remains invalid. The separate obsolete Length in the encryption dictionary still causes rejection. The check covers preserved entries, new entries, version upgrades and a requested byte-for-byte copy. Processing the complete candidate catches a deprecation introduced through an otherwise unrelated edit. A private dictionary with similar key names does not acquire a standard role through spelling alone.

The policy also checks semantic diagnostics for grouped links and deprecated signature algorithms. In particular a detached CMS signature can use a retired digest even when its container type is current. The typed inspection distinguishes signature reference and seed dictionaries, Web Capture image identifiers, retired Adobe character collections and the three legacy counts in a legal attestation.

Strict incremental output also rejects incomplete validation, including a reported extension or presentation limitation that the compatibility writer can preserve. For a PDF 2.0 target it requires fixed external input bytes before revision generation. The original input, permissions, signature restrictions and structural checks continue to apply. Existing limitations can independently prevent a checked revision. For example, the compatibility checked path reports incomplete validation for dynamic XFA. A separate unchecked compatibility save can still update supported bound XFA data.

### Complete output from any producer

```csharp
var report = PdfDocument.WriteCheckedOutput(
    Pdf20WritingPolicy.RejectKnownDeprecations, destination,
    generatedBytes, password: password, cancellationToken: token);
```

Use this entry point for an already assembled, self-contained file, including a signed file, when the producer has already applied the document's access and signing restrictions. It takes a private snapshot of at most 256 MiB and validates the same bytes it will write. A recovered file, incomplete validation, error, policy rejection or cancellation before commit leaves the destination untouched. The producer owns authorization, signature handling and any required I/O rollback once the write starts. The operation preserves the supplied bytes exactly on success. A certificate can be supplied for recipient-protected input.

## Boundaries and verification

Strict preflight is an explicit application choice. The compatibility reader and the lighter suppression flags remain available. Applications can use the checked revision API directly or validate final bytes from other save, signing and conversion paths before publishing them. Selecting a reading policy does not select a writing policy. Recognition depends on the implemented typed graph and content diagnostics. These checks cannot certify every private extension or establish ISO conformance. [Cross-entry controls](../tools/PdfCheck/test_iso_interaction.py) compare generated protected output and both versions of a deprecated candidate, check failed writes and count provider invocations.

[Paired controls](../tools/PdfCheck/test_deprecation_policy.py) compare rendered and printed pixels, hit tests, host offers, deferred data, version changes and reopened candidates. They check a newly created Web Capture, a legacy fill operator, protected writes and false positives in private dictionaries. [Prepress controls](../tools/PdfCheck/test_deprecation_prepress.py) compare grouped and ungrouped plates, PostScript proof settings, stored and stale traps and OPI replacements. [Writing controls](../tools/PdfCheck/test_deprecation_writer.py) exercise generated protected documents, new metadata, signature subfilters, digest methods and the crypt filter exception in both editions. The [test driver](../tools/PdfCheck/DeprecationExercise.cs) uses a denying action host and memory-only output streams.
