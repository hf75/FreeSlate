# PDF name registration checks

Three source locations share an external dependency. The reader can decide each case for the effective revision when it has the dictionary or tag role and the relevant registration evidence. A public list cannot reconstruct every historical decision. The checks keep an unresolved case visible when a required input is missing.

## Which rule applies

| Source and review item | Whose obligation | Reader decision |
|---|---|---|
| PDF 1.7 §7.3.7 item 20 and PDF 2.0 §7.3.7 item 24 | A writer choosing a dictionary type, including a private one | Check the decoded `Type` value against ISO selectors or applicable registrations. A key spelled `Type` in a resource map can instead be an arbitrary resource name. `Subtype` has a separate name check. |
| PDF 1.7 §14.6.1 item 6 | A writer introducing a marked-content tag | Recognize the standard tags. For other tags apply the legacy registration decisions to the first operand of MP, DP, BMC and BDC. EMC has no tag operand. A logical role mapping only explains local meaning. |
| PDF 2.0 §14.6.1 | A writer introducing a tag outside the ISO and logical structure definitions | The [EC3 correction for issue 334](https://pdf-issues.pdfa.org/32000-2-2020/clause14.html#H14.6.1) recommends a second-class name. The reader gives advice independently of any PDF 1.7 registration decisions. |

PDF 1.7 §14.6.3 identifies `Pgf` for line sequences and `Clip` for the enclosing clipping sequence. The [tag check](../src/FreeSlate/Pdf/MarkedValidation.cs) now recognizes both in that edition. The example label `ClippedText` alone supplies no registration evidence. [EC3 Table 352a](https://pdf-issues.pdfa.org/32000-2-2020/clause14.html#Table352a) explains the removal of the earlier clipping tags and `TagSuspect` from PDF 2.0.

## Evidence and uncertainty

[Adobe's public list](https://github.com/adobe/pdf-names-list#additional-details) records second-class prefixes added since 2008. Adobe keeps earlier records separately. The [PDF Association's discussion of older private registrations](https://pdfa.org/download-area/publications/Understanding-private-data-in-PDFA.pdf#page=16) confirms the disclosure constraint. A name missing from a snapshot can have a valid older registration. The [Annex E corrections](https://pdf-issues.pdfa.org/32000-2-2020/clauseAnnexE.html) also distinguish internal XX usage from public registration.

The [local evidence API](../src/FreeSlate/Pdf/NameRegistrations.cs) keeps type decisions and legacy tag decisions in separate sets. Supply approvals or denials only from records verified by the application. Neither an embedded extension declaration nor an observed spelling establishes that a particular developer owns a name. The validator consults no remote service.

| Setting | Effect |
|---|---|
| `RequireEvidence` | Require an applicable ISO selector, exact record or recognized prefix. A private XX name, document role or known profile alone leaves the result incomplete. |
| `RequireExactNames` | Require individual decisions for nonstandard names. This optional policy is stricter than a prefix lookup. A specific denial takes precedence over prefix membership. |
| `InspectAllTypes` | In addition to the normal schema and private payload traversal, inspect the current index, including unused dictionaries, object stream members and nested direct values. |
| `SourceSha256` | Bind all supplied evidence to the exact input from the stream's initial position to its end. This includes bytes preceding a PDF header. A mismatch discards approvals, denials, prefixes, private keys and role hints. The requested checking policy remains active. |
| `DictionaryRoles` | Resolve ambiguous Type keys at individual object locations. Assignments require a matching source digest and enable full inspection. |

Without an evidence requirement, unresolved names in identified payloads and legacy tags retain the existing advisory behavior. For a strict review use both `InspectAllTypes` and `RequireExactNames`. A digest checks that the evidence belongs to the intended input. The caller still verifies its origin, including any external stream data supplied separately.

## An ISO key used as a descriptive Type

Sections 7.3.5 and 7.3.7 identify PDF names by their decoded bytes and require dictionary keys to be names. Annex E.2 classifies the names defined by ISO 32000 as first-class names. The three names below are defined keys in both editions. The tables for their target dictionaries specify no Type entry. Annex I.3 describes how readers handle additional entries.

| Incoming link and matching Type value | Key definition in PDF 1.7 / PDF 2.0 | Target dictionary |
|---|---|---|
| Catalog → `MarkInfo` | §7.7.2, Tables 28 / 29 | §14.7.1, Tables 321 / 353 |
| Catalog → `ViewerPreferences` | §7.7.2, Tables 28 / 29 | §12.2, Tables 150 / 147 |
| Structure tree root → `ParentTree` | §14.7.2, Tables 322 / 354 | §7.9.7, Table 37 in both editions |

The [context check](../src/FreeSlate/Pdf/RegistrationScope.cs) records `TypeCandidate` with basis `StandardKey` when the decoded value repeats the key that introduced this exact dictionary. This interpretation covers the name requirement only. It adds no mandatory selector, new semantics or registry entry. The normal dictionary and number tree checks still apply.

The effective catalog or its structure tree root must supply the actual link, and the feature must exist in the file version. A child under `Kids`, an unlinked dictionary and an unrelated private payload receive no such recognition. Conflicting standard links produce `AmbiguousRole` and an incomplete check. Resource map keys retain their separate role. A different or malformed value receives no automatic approval from this rule.

## Resolve a candidate locally

Run `PdfCheck validate file.pdf --registered-names names.json` or use `PdfDocument.ValidateWithRegisteredNames`. Applications combining the check with local fonts, a proof profile or external streams can set [PdfValidationOptions.Registrations](../src/FreeSlate/Pdf/ValidationOptions.cs). Start with an evidence file containing the two strict settings. The following PowerShell example creates a file-specific input for a synthetic document where object 5 contains an application map at the first element of its `Older/Key` array and a type discriminator at the second. Use the actual producer-confirmed locations for the document under review.

```powershell
$evidence = @{
    InspectAllTypes = $true
    RequireExactNames = $true
    SourceSha256 = (Get-FileHash -Algorithm SHA256 -LiteralPath file.pdf).Hash
    DictionaryRoles = @(
        @{ ObjectNumber = 5; Path = @('Older/Key', '0'); Usage = 'NameMap' }
        @{ ObjectNumber = 5; Path = @('Older/Key', '1'); Usage = 'TypeSelector' }
    )
}
$evidence | ConvertTo-Json -Depth 6 | Set-Content -Encoding utf8NoBOM -LiteralPath names.json
```

[An address](../src/FreeSlate/Pdf/RegistrationScope.cs) starts at a live indirect object. Omit `Path` for that object itself. Each step selects a direct dictionary value by decoded key or an array member by zero-based decimal index. Start a new address at each indirect reference. Address the actual object behind an alias. A declared name map still has its nested dictionaries inspected. ISO roles and previously identified private payload checks take precedence.

Use `DictionaryTypes` and `LegacyMarkedTags` for exact positive decisions, `DeniedDictionaryTypes` and `DeniedLegacyMarkedTags` for exact negative decisions. See [the input conventions](pdf-annex-review.md#registration-evidence-for-private-types-and-pdf-17-tags) for byte spelling and size constraints. The additional role list permits up to 4,096 unique addresses, 64 steps per path, 65,536 steps in total and 1 MiB of decoded keys. The CLI continues to limit the entire evidence file to 2 MiB. Keep real evidence files and source digests local.

## Interpret the result

- A valid selector under either possible interpretation can pass without an extra role hint. A denial or malformed value needs an identified selector role before it becomes an error.
- `DictionaryRoleUnknown` requests producer context. `DictionaryRoleConflict` and `DictionaryRoleUnavailable` identify conflicting or unusable addresses. `RegistrationSourceMismatch` requests evidence for the actual input.
- `DictionaryRegistrationUnknown` and `MarkedTagRegistrationUnknown` indicate missing required evidence. An exact rejection yields `DictionaryRegistrationDenied` or `MarkedTagRegistrationDenied` in the corresponding role.
- `RegistrationObjectUnreadable` identifies an active object that could not be decoded. `DictionaryInspectionIncomplete` covers an interrupted graph walk. Free entries and superseded objects require no current decision. A separate earlier revision needs its own review.
- A limitation sets `Completed` to false. An independent error can coexist with that state. Inspect both `Outcome` and `Completed`. Reports contain counts by context and basis, without the private selector or tag values.

## Corpus check

For a separate exact-name pass use the following local JSON policy. It requests all dictionary roles and exact registrations without supplying any additional approvals.

```json
{"RequireExactNames":true,"InspectAllTypes":true}
```

Run `PdfCheck validate directory --registered-names policy.json` for each of the three input directories, then use the same policy with the [explicit resource replay](pdf-diagnostic-review.md#resource-recheck). In the 6,512-file comparison, the three descriptive key contexts explain 9,816 entries in 3,272 documents. There were no remaining unknown or ambiguous dictionary roles. With the local resources present, 6,500 files completed the additional exact-name check. Twelve PDF 1.7 files lacked individual historical tag evidence, including seven covered by the original 21-file replay. Each of the twelve also had independent errors. All original pages and previous errors were retained.

## Reproduce the checks

Use a current PdfCheck host with the locally supplied editions, the two pinned registry extracts and the public [PDF Association examples](https://github.com/pdf-association/pdf20examples). Run from the repository root. The optional last switch uses a local validation manifest and PyMuPDF plus pypdf to count selected operators independently.

```powershell
python -B tools/PdfCheck/name_registry.py --check-sources --verify-reader
python -B tools/PdfCheck/registration_sources.py --verify-reader --verify-examples --legacy-sample artifacts/pdf/current-spec.jsonl
```

The [source comparison](../tools/PdfCheck/registration_sources.py) reconciled 110 public prefixes across the CSV, workbook and embedded snapshot. The local editions yielded 98 and 126 text blocks beginning with a Type name entry. Including prose and artifact entries, the selector comparison covered 92 distinct candidates in PDF 1.7 and 119 in PDF 2.0. EC3 issue 109 touches the wording in the extensions table. The selector remains unchanged. Every candidate retained its standard classification in the face of a synthetic denial. The text-block search depends on the layout of these specific editions.

All seven pinned public examples retained their baseline findings under full, exact checking. Six had no reported violations. One retained pre-existing violations. The offset-header example caught a digest mismatch in an earlier implementation.

In the local sample, the counts in twelve PDF 1.7 documents matched 29 uses of `PlacedGraphic`, two of `TouchUp_TextEdit` and one of `PlacedPDF` in the unverified group. Eleven uses of `Title` and two of `Subtitle` matched the local-role group. The comparison checks counts per document. The [PDF Association's subtitle example](https://pdfa.org/techniques-for-accessible-pdf/subtitle-correctly-tagged/UA1_Tpdf-H_06/) illustrates the distinction between local role mapping in PDF 1.7 and the standard Title role in PDF 2.0. No public primary record establishing individual registration of these labels was found. All five retain their PDF 1.7 evidence requirements.

[Regression tests](../tools/PdfCheck/test_registration_closure.py) exercise the four tag-bearing operators, unused and detached programs, every public prefix, stale input, role conflicts, direct arrays, aliases, compressed members and an unreadable object stream alongside an independently denied selector. The results describe these checks and their inputs. They do not establish registry ownership or full ISO conformance.
