# Combined PDF checks

The [baseline](../catalog/format/pdf/crosschecks.tsv) identifies 210 cross-cutting locations and 11 limitations by edition, clause and local item number. Every active item requires its [explicit examples](../catalog/format/pdf/review.tsv) and all registered examples in its additional scope. A scope selects a product role, a clause with its descendants, or the entire edition. Commas combine scopes. Editorial context carries no test credit.

The full run passed 3,378 tests with optional comparisons enabled. All 3,708 registered rules have a passing example. The table counts distinct rules and test methods per row. Rows overlap. The tests cover selected inputs and product paths. Neither broad scopes nor passing examples establish full ISO or external format conformance.

| PDF | Chapter | Items | Example | Context | Limit | Rules | Test methods |
|---|---|---:|---:|---:|---:|---:|---:|
| 1.7 | 2 | 6 | 6 | 0 | 0 | 2946 | 2358 |
| 1.7 | 7 | 11 | 11 | 0 | 0 | 314 | 270 |
| 1.7 | 8 | 4 | 3 | 0 | 1 | 310 | 254 |
| 1.7 | 10 | 1 | 1 | 0 | 0 | 267 | 212 |
| 1.7 | 12 | 18 | 17 | 1 | 0 | 465 | 412 |
| 1.7 | 14 | 45 | 45 | 0 | 0 | 353 | 295 |
| 1.7 | C | 2 | 2 | 0 | 0 | 20 | 15 |
| 1.7 | E | 2 | 2 | 0 | 0 | 12 | 12 |
| 1.7 | F | 8 | 8 | 0 | 0 | 72 | 48 |
| 1.7 | G | 4 | 4 | 0 | 0 | 19 | 18 |
| 1.7 | L | 1 | 1 | 0 | 0 | 11 | 11 |
| 2.0 | 3 | 2 | 2 | 0 | 0 | 3557 | 2787 |
| 2.0 | 6 | 9 | 9 | 0 | 0 | 3557 | 2787 |
| 2.0 | 7 | 18 | 18 | 0 | 0 | 399 | 344 |
| 2.0 | 8 | 2 | 2 | 0 | 0 | 301 | 238 |
| 2.0 | 9 | 5 | 5 | 0 | 0 | 32 | 32 |
| 2.0 | 12 | 16 | 16 | 0 | 0 | 491 | 426 |
| 2.0 | 14 | 50 | 50 | 0 | 0 | 453 | 357 |
| 2.0 | E | 3 | 3 | 0 | 0 | 12 | 12 |
| 2.0 | F | 6 | 6 | 0 | 0 | 72 | 48 |
| 2.0 | G | 1 | 1 | 0 | 0 | 19 | 18 |
| 2.0 | K | 3 | 3 | 0 | 0 | 65 | 63 |
| 2.0 | L | 2 | 2 | 0 | 0 | 7 | 6 |
| 2.0 | O | 1 | 1 | 0 | 0 | 16 | 14 |
| 2.0 | Q | 1 | 1 | 0 | 0 | 140 | 107 |

The 221 locations comprise 219 with scoped examples, 1 with editorial context and 1 with remaining limitations.

## Previously limited locations with scoped examples

These examples apply to the stated processing paths. Preconditions and resource limits continue to apply. The normal reader retains its input budget.

- **PDF 1.7 §7.3.7 (20)** With complete local decisions, inspect effective Type entries including unlinked objects and distinguish selectors from resource names. In full inspection with exact evidence required, a missing role or decision, an unreadable object or a stale source binding leaves the check incomplete. A confirmed denial in the selector role is an error. Historical records and private role declarations remain external inputs. A matching descriptive Type at the actual MarkInfo, ViewerPreferences or ParentTree link is an ISO-defined key name. Conflicting roles stay incomplete.
- **PDF 1.7 §7.3.8.1 (1)** Transfer 64-bit stored ranges and lossless decoded windows, including an independently sized stream beyond four GiB. The caller budgets decoded bytes. This path requires a stable, clear, single-directory input, direct supported filters and bounded metadata. Ordinary page loading retains its limits.
- **PDF 1.7 §8.8.2 (18)** Resolve unique permitted BaseFont names, including multiple master instances, in each current scope.
- **PDF 1.7 §8.8.2 (20)** Check direct and derived references to PDF procedure sets and report candidates as advice.
- **PDF 1.7 §14.6.1 (6)** Check MP, DP, BMC and BDC operands against ISO-defined tags and caller-verified decisions in the legacy tag namespace. Exact checking rejects denials and reports absent or stale evidence as incomplete. A public prefix, local role or observed spelling alone cannot prove individual historical registration.
- **PDF 2.0 §3.15 (1-2)** Opt-in preflight rejects recognized deprecations and incomplete validation before returning a PDF 2.0 document or committing checked output. Preserve mandatory reading and crypt filter rules. Compatibility modes remain available.
- **PDF 2.0 §7.3.7 (24)** With complete local decisions, inspect effective Type entries including unlinked objects and distinguish selectors from resource names. In full inspection with exact evidence required, a missing role or decision, an unreadable object or a stale source binding leaves the check incomplete. A confirmed denial in the selector role is an error. Historical records and private role declarations remain external inputs. A matching descriptive Type at the actual MarkInfo, ViewerPreferences or ParentTree link is an ISO-defined key name. Conflicting roles stay incomplete.
- **PDF 2.0 §7.3.8.1 (1)** Transfer 64-bit stored ranges and lossless decoded windows, including an independently sized stream beyond four GiB. The caller budgets decoded bytes. This path requires a stable, clear, single-directory input, direct supported filters and bounded metadata. Ordinary page loading retains its limits.
- **PDF 2.0 §7.7.4 (19)** Writer and file condition for all EmbeddedFiles keys of an unencrypted wrapper. Use the actual source declaration and independent generation. Check a trusted writer receipt or exact producer records for an existing file. Containment or known derivation fails. Missing provenance leaves the naming audit incomplete.

## Remaining boundaries

- **PDF 1.7 §8.8.2 (19)** Compare supplied observations for one invocation with the selected program and resource bindings. Check other listed font types in each PDF 1.7 fragment. Mixed inventories with unproved dynamic lookup, unavailable bytes or exhausted checks remain incomplete. The reader refuses checked extraction on insufficient evidence and the writer does not insert source programs.
