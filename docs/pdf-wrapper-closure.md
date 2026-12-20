# Public names of encrypted PDF attachments

## What the requirement covers

ISO 32000-2:2020, 7.7.4, Table 32 assigns a condition to the public names chosen when producing an unencrypted wrapper. Every key in its `EmbeddedFiles` tree must avoid disclosing the encrypted document's actual file name, both by inclusion and by derivation. [EC3 issue 214](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html#H7.7.4) makes the byte-string interpretation important. Matching the public key to the referenced `F` or `UF` is a recommendation. That match alone says nothing about the private original.

[Section 7.9.6 with EC3 issue 214](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html#H7.9.6) permits a producer to choose a consistent encoding for a name tree. A byte string need not identify its encoding under [7.9.2.4](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html#H7.9.2.4). For an additional encoding, supply the known spelling via `PdfPayloadSourceName.Named(originalBaseName, originalBytes)`. This compares the exact byte sequence wherever it occurs, without guessing a local code page. A different encoding or transformation whose history is unavailable still requires the producer's evidence.

The applicability checks follow 7.6.7, 7.7.2 and 12.3.5. They identify a hidden collection, its default member by exact key bytes, the corresponding catalog association, the encrypted payload declaration and an embedded stream. Section 7.11.3 also protects the selected payload's `F` and `UF` values. [EC3 issue 529](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html#H7.6.7) removes the single-member restriction from 7.6.7. The parallel wording in 12.3.5.1 still calls for one entry. The writer emits one entry. The audit checks every key when companions exist, including keys below intermediate tree nodes. It rejects ambiguous payload selections.

The rule concerns the producer's choice and the resulting file. A reader cannot recover an arbitrary naming history from a public byte string. The implementation therefore distinguishes the producer's evidence, direct observations and unresolved cases. The separate audit evaluates the active revision. It never opens the inner document, executes an action or looks up a file named by the PDF.

## Issuing and checking a wrapper

The [independent writer](../src/FreeSlate/Pdf/PayloadNameReceipt.cs) accepts the true original basename or an explicit declaration that the payload never had a name. It also checks the basename of a directly supplied file stream. The generated alias uses 32 random ASCII letters and digits with the same format for every source. Private spellings may veto a collision. They never supply characters to the generator. The tree key, collection selection and both file names share those bytes. The conventional writer still accepts caller-selected aliases and supports the optional handler hint. Such aliases remain the producer's responsibility.

An application can retain the in-process receipt or sign it for later use. The following calls assume an already configured issuer and an independently trusted verification key.

```csharp
var source = PdfPayloadSourceName.Named(originalBaseName);
var receipt = PdfDocument.WriteIndependentPayloadWrapper(output, encryptedPdf, source);
byte[] signature = receipt.Sign(issuer);

using var reopened = PdfDocument.Open(wrapperPath);
var verified = reopened.VerifyPayloadNameReceipt(trustedIssuer, signature)
    ?? throw new InvalidDataException("Wrapper naming receipt did not verify.");
var audit = reopened.AuditEncryptedPayloadNames(receipt: verified);
```

The optional detached signature uses ECDSA with SHA-256 and DER encoding. The signed message concatenates the ASCII identifier `FreeSlate/PDF/independent-payload-names/v1`, one zero byte and the binary SHA-256 digest of the complete wrapper. Prefixes, suffixes and later saves change the input. The detached statement includes no private filename or hash of that filename. An imported receipt cannot be signed again through the receipt API.

The application selects a trusted producer. A key obtained alongside a statement cannot establish that trust by itself. A verified statement covers the naming operation under the supplied origin declaration. The accuracy of that declaration, the encryption of the attachment and the safety of any earlier data preserved inside it require separate evidence. ISO 32000 does not require this receipt format.

## Existing files

Use [`AuditEncryptedPayloadNames`](../src/FreeSlate/Pdf/PayloadNameAudit.cs) on the opened wrapper. Without a declaration or receipt, the audit inventories unknowns. A named original permits direct containment checks even when the producer's history is unavailable. The [archive API](../src/FreeSlate/Pdf/PayloadNameEvidence.cs) binds trusted historical records to the complete wrapper digest, the individual role and the exact bytes of each PDF string. Matching the digest identifies a file. The archive must establish the reliability of its own records.

The [command-line check](../tools/PdfCheck/PayloadNameAuditCheck.cs) accepts one JSON object on standard input, keeping private names out of process arguments and summaries.

```text
PdfCheck payload-name-audit wrapper.pdf
PdfCheck payload-name-audit wrapper.pdf trusted-issuer.der
```

| Input | Meaning |
|---|---|
| `{}` | Inventory without history. |
| `Original` | Actual private basename for containment and similarity checks. |
| `OriginalHex` | Optional hexadecimal spelling of the complete original basename in the producer's encoding. Requires `Original`. Keep both fields private. |
| `Original`, `WrapperSha256`, `Evidence` | Trusted records with the archived 64-digit hexadecimal digest. Each array entry has a `Field` of `EmbeddedFiles`, `F` or `UF`, a hexadecimal `Value` and an `Origin` of `Independent` or `Derived`. |
| `Nameless` set to true and `WrapperSha256` | The trusted archive declares that no original name ever existed. |
| `Signature` | Base64 detached signature. Supply the trusted DER SubjectPublicKeyInfo as the second file argument. An optional `Original` enables an additional containment check. |

| Result | Interpretation |
|---|---|
| `WriterConfirmed` | The receipt, complete wrapper and issued public name layout agree. |
| `DeclaredIndependent` | Trusted declarations cover all present roles and no full source spelling was found. |
| `DeclaredNameless` | The producer explicitly declared that no source name existed. |
| `ViolationsFound` | A full source spelling was found or a producer record identifies a derivation. This result takes precedence over missing evidence elsewhere. |
| `Incomplete` | One or more origins remain unknown. A suspected transformation alone cannot establish its actual history. |

Exit codes are 0 for the three evidenced outcomes, 1 for violations, 2 for invalid inputs or rejected evidence and 3 for incomplete inspection. Role counts separate the directory condition from the two file specification fields. `SimilarWithEvidence` keeps spelling similarities visible even when trusted provenance accounts for them. The generic PDF validation command remains a separate structural check.

## Reproducible checks

The focused run on 20 December 2026 passed all 34 tests, including 12 new controls. To repeat it, point `PDFCHECK_DLL` at a built PdfCheck host and run the following command from `tools/PdfCheck`.

```text
python -B -m unittest test_wrapper_closure test_payload_independent test_payload_privacy test_payload_names test_payload_origin test_public_names test_payload_wrapper
```

The [paired tests](../tools/PdfCheck/test_wrapper_closure.py) exercise a FreeSlate writer and an independent pypdf producer using original fixtures. Python cryptography verifies the detached signature, while pypdf and PyMuPDF recover the original attachment bytes. Mutation controls change the issuer, file prefix, suffix, same-length content and incremental revision. A separate signer supplies valid statements about files with a wrong key format or a mismatched `UF`. Both files fail the issued-layout checks.

The external writer uses a fixed public identifier for one file and reverses the private stem for another. Both pass the ordinary structural checks. Both naming audits remain incomplete without history. With the matching producer records, the first returns `DeclaredIndependent` and the second returns `ViolationsFound`. Tests also cover embedded binary spellings in UTF-8, UTF-16 in both byte orders, PDFDocEncoding and an explicitly supplied CP932 spelling, malformed trees and associations, absent and duplicate evidence, unequal byte representations of the same text and missing optional `UF`.
