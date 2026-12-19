# PDF signature and timestamp checks

FreeSlate reports five different questions. A match for one question leaves the others open.

| Question | API | What a positive result means |
|---|---|---|
| Which bytes were signed? | `PdfSignature.Coverage`, `CoveredRevision` | A verified prefix ends at the indicated save. The active file can have later revisions. |
| Is the signature intact? | `PdfSignature.Integrity` | The content digest, required signer bindings and supported cryptographic signature agree. |
| Which signer is trusted at a given instant? | `VerifySignatureChains` | The supplied roots and verification policy accept a certificate path. Check revocation separately. |
| What evidence establishes an earlier time? | `VerifySignatureHistory` | A chain of authenticated document timestamps covers the earlier revisions and evidence used. |
| Do later modifications respect the signed rules? | `CheckSignatureChanges` | The supported changes in all verified later saves were compared with the original transforms. |

## Algorithms and identifiers

The reader verifies the legacy raw PKCS#1 form with a certificate or certificate chain, encapsulated SHA-1 over the covered file and detached [CMS](https://www.rfc-editor.org/rfc/rfc5652.html) signatures. It also checks CAdES signing-certificate bindings, the digest in signed attributes and [algorithm protection](https://www.rfc-editor.org/rfc/rfc6211.html). A compatibility read does not relax the default digest policy.

ISO/TS 32001 and 32002 are separate extensions. The file diagnostic checks both the declarations and actual use. [Algorithm fixtures](../tools/PdfCheck/test_signature_algorithms.py) use independently created RSA, RSA-PSS, DSA, ECDSA and EdDSA keys and values. These include the 18 NIST and Brainpool curve and digest pairings, adverse combinations, SHA-3 RSA identifiers, Ed25519 with SHA-512 and Ed448 with a 512-bit SHAKE256 digest. The code checks [EdDSA parameters](https://www.rfc-editor.org/rfc/rfc8410.html), [CMS EdDSA identifiers](https://www.rfc-editor.org/rfc/rfc8419.html), [SHAKE](https://www.rfc-editor.org/rfc/rfc8702.html), [EC public keys](https://www.rfc-editor.org/rfc/rfc5480.html) and [SHA-2 conventions](https://www.rfc-editor.org/rfc/rfc5754.html). [BouncyCastle.Cryptography 2.7.0](https://www.nuget.org/packages/BouncyCastle.Cryptography/2.7.0) provides additional cryptographic primitives. The [license notice](../src/FreeSlate/Pdf/BouncyCastle-LICENSE.md) accompanies the implementation.

## Offline evidence

The caller supplies trust anchors and a verification instant. Local intermediates, certificates included with the signature and opt-in document evidence can help build a path. They do not become anchors. The checks use no issuer download or online revocation service.

* [CRL tests](../tools/PdfCheck/test_crl_scope.py) cover distribution points, reason masks, indirect signers, issuer inheritance, base and delta sequencing and the distinction between permanent revocation and release from hold under [RFC 5280](https://www.rfc-editor.org/rfc/rfc5280.html).
* [OCSP tests](../tools/PdfCheck/test_ocsp.py) cover responder identifiers, direct and delegated authority, signed status, applicable issuer and serial, freshness, mixed evidence and revocation precedence under [RFC 6960](https://www.rfc-editor.org/rfc/rfc6960.html). The maximum age for a response without a next update is configurable. Absence of status evidence never proves good standing.
* [DSS and VRI tests](../tools/PdfCheck/test_dss.py) cover the catalog inventory, DER and object references, validation-related timestamps, the VRI lookup key and its relationship with the DSS lists. `UseEmbeddedEvidence` selects on-file data for independent verification. An index key makes no trust decision.
* [Timestamp tests](../tools/PdfCheck/test_timestamp_policy.py) check [RFC 3161](https://www.rfc-editor.org/rfc/rfc3161.html) message imprints, [ESS](https://www.rfc-editor.org/rfc/rfc2634.html) and [ESSCertIDv2](https://www.rfc-editor.org/rfc/rfc5035.html) certificate binding, including [RFC 5816](https://www.rfc-editor.org/rfc/rfc5816.html), TSA identity, issuance interval, policy, nonce, ordering and noncritical extension value hashes. Unknown critical extensions prevent verification. A damaged unsigned timestamp has its own diagnostic even if its parent signature remains intact.
* [Archive tests](../tools/PdfCheck/test_signature_history.py) revisit verified byte prefixes in reverse order. A later trustworthy timestamp can establish an earlier verification instant. A removed signature, unsigned tail, broken renewal or impossible chronology prevents a verified history. The caller's selected clock remains the initial instant.

## Signed changes

The reader identifies the original signed transforms in each save. It checks consecutive semantic states so that later undo cannot mask a prohibited intermediate revision. Each changed item identifies its revision and any violated rules. A signature can remain cryptographically intact after a prohibited edit.

* DocMDP detects disallowed changes. An indirect link from `Perms` also enables enforcement during editing. Level 1 forbids ordinary changes, level 2 permits filling, signing and spawning existing templates, and level 3 adds annotation changes. PDF 2.0 separately allows updates for validation evidence and document timestamps.
* FieldMDP applies to fully qualified names, including descendants. The signed field lock is compared to the transform. A later lock may tighten the effective permission. The form editor and local resets retain historical locks even if the current save omits them.
* UR and UR3 rights are reported separately from security-handler permissions. Recognition requires a caller-authorized signer fingerprint, a valid certificate path, an acceptable revocation result and a verified history. The reader never executes an action based on a declared capability.
* The `Legal` inventory estimates counts from reachable objects in the selected save. Repeated references to the same dictionary count once. Counts may differ after permitted edits. The author text is an unverified declaration.

[Signed-change fixtures](../tools/PdfCheck/test_signature_changes.py) cover both editions, a shared appearance and content stream, annotation edits, structural changes, a restored page, deleted controls, template instantiation, timestamps, field trees and explicitly authorized usage-rights signers.

## Independent measurements

The following local scripts use pyHanko 0.38.2 as an independent generator and verifier. Their temporary hierarchies, signing keys and timestamps are test data. They are never imported into a trust store.

| Script | Cases | Result |
|---|---:|---|
| [Timestamp renewal](../tools/PdfCheck/timestamp_compare.py) | 6 | All six four-save histories verified. Each combines an author signature with a signature timestamp and two document timestamps, varying SHA-256, SHA-384, SHA-512 and the xref representation. Legacy ESS binding was explicitly enabled for the test TSA. |
| [Certification](../tools/PdfCheck/certification_compare.py) | 32 | All 32 modification decisions matched for PDF 1.7 and 2.0 with tables and streams, three permission levels, approvals and page rotations. The generator rejects a second signature at level 1. The dedicated fixtures test that prohibited case independently. |

All 16 PDF 2.0 certification files omitted `DigestMethod` on signature references. EC3 correction 117 makes this entry optional and deprecated in Table 256. The repeated comparison matched all 32 modification classifications and complete history verdicts without any missing-digest finding.

The [independent annotation comparison](pdf-incremental-results.md) exercises a separate permission decision. FreeSlate permits the four level-3 annotation additions. The pyHanko 0.38.2 default comparison policy lacks support for this level and marks all four as suspicious. Both readers agree on the cryptographic integrity of the signed revision. The four policy disagreements remain a compatibility concern.

## Detached PDF 2.0 signatures

[The profile reader](../src/FreeSlate/Pdf/PadesProfiles.cs) checks ISO 32000-2, 12.8.3.4 independently of byte integrity. A signed contradiction between the PDF dictionary and the CMS attributes can have a matching digest, a valid certificate path and a rejected profile. The [CMS encoding rules](https://www.rfc-editor.org/rfc/rfc5652.html#section-11) govern signing time, content type and message digest. Certificate binding uses [ESS](https://www.rfc-editor.org/rfc/rfc5035.html#section-3). Attribute identifiers and constraints follow [ETSI EN 319 122-1 V1.1.1, 5.2](https://www.etsi.org/deliver/etsi_en/319100_319199/31912201/01.01.01_60/en_31912201v010101p.pdf) and the [ESS content attributes](https://www.rfc-editor.org/rfc/rfc2634.html#section-2.9).

* `PdfSignature.Pades` separates BES from an explicit policy reference, reports the claimed time, presence of signer location, commitment OID and assertion counts. It reports prohibited, misplaced, repeated and malformed attributes. The reader does not expose a postal address. Certified attributes and external assertions require further evaluation.
* A signed content timestamp covers the original byte ranges. An unsigned signature timestamp covers the signature value. Each token has its own imprint, certificate path and status evidence. Only a verified signature timestamp can satisfy a local requirement for that timestamp type.
* `VerifySignatureChains` applies local rules after verifying the path. Explicit policy evaluation requires an independently approved version and evaluator. An absent rule or an unknown policy hash leaves policy status unchecked. A different hash or a failed local constraint rejects the policy. The generic file checker has no local rules, so it reports the need for them. The viewer identifies this limit even for matching bytes.
* [Paired cases](../tools/PdfCheck/test_pades.py) cover missing or duplicate signers and attributes, conflicting metadata, a signed bad content imprint, policy identity, hash and local constraints. The [independent writer](../tools/PdfCheck/pades_compare.py) produced 24 PDF 2.0 signatures using pyHanko 0.38.2. All combinations of xref table or stream, SHA-256, SHA-384 or SHA-512, BES or explicit policy, and zero or two timestamps matched. All 12 explicit cases produced an incomplete result before the policy was provided and satisfied its conditions afterwards. The fixture explicitly allows the test TSA's legacy ESS binding. The offline checks used generated certificates and CRLs.

## Limits

The supported input profile uses bounded DER, one signer per PDF signature, supported algorithm identifiers and explicit trust inputs. Unknown critical extensions, unevaluated policy requirements, unsupported encodings, unavailable cryptographic platforms and missing evidence yield an adverse or incomplete result. Signature comparison is conservative for unusual rewrites. Unclassified structures do not become authorized form filling. Ambiguous identities, damaged history and processing limits can preclude comparison. The historical algorithms bound input to 128 revisions and 512 MiB of cumulative prefix lengths. Snapshot comparison additionally limits dependency traversal, hashes and reported changes. The implementation is an offline reader and verifier. It does not certify a document's legal effect.
