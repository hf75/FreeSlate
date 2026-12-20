# Combined PDF checks

The [baseline](../catalog/format/pdf/crosschecks.tsv) identifies 210 cross-cutting locations and 11 limitations by edition, clause and local item number. Every active item requires its [explicit examples](../catalog/format/pdf/review.tsv) and all registered examples in its additional scope. A scope selects a product role, a clause with its descendants, or the entire edition. Commas combine scopes. Editorial context carries no test credit.

The full run passed 3,321 tests with optional comparisons enabled. All 3,651 registered rules have a passing example. The table counts distinct rules and test methods per row. Rows overlap. The tests cover selected inputs and product paths. Neither broad scopes nor passing examples establish full ISO or external format conformance.

| PDF | Chapter | Items | Example | Context | Limit | Rules | Test methods |
|---|---|---:|---:|---:|---:|---:|---:|
| 1.7 | 2 | 6 | 6 | 0 | 0 | 2902 | 2314 |
| 1.7 | 7 | 11 | 10 | 0 | 1 | 300 | 256 |
| 1.7 | 8 | 4 | 3 | 0 | 1 | 290 | 234 |
| 1.7 | 10 | 1 | 1 | 0 | 0 | 267 | 212 |
| 1.7 | 12 | 18 | 17 | 1 | 0 | 463 | 410 |
| 1.7 | 14 | 45 | 44 | 0 | 1 | 348 | 290 |
| 1.7 | C | 2 | 2 | 0 | 0 | 20 | 15 |
| 1.7 | E | 2 | 2 | 0 | 0 | 11 | 11 |
| 1.7 | F | 8 | 8 | 0 | 0 | 72 | 48 |
| 1.7 | G | 4 | 4 | 0 | 0 | 19 | 18 |
| 1.7 | L | 1 | 1 | 0 | 0 | 11 | 11 |
| 2.0 | 3 | 2 | 2 | 0 | 0 | 3523 | 2753 |
| 2.0 | 6 | 9 | 9 | 0 | 0 | 3523 | 2753 |
| 2.0 | 7 | 18 | 16 | 0 | 2 | 376 | 321 |
| 2.0 | 8 | 2 | 2 | 0 | 0 | 301 | 238 |
| 2.0 | 9 | 5 | 5 | 0 | 0 | 32 | 32 |
| 2.0 | 12 | 16 | 16 | 0 | 0 | 489 | 424 |
| 2.0 | 14 | 50 | 50 | 0 | 0 | 453 | 357 |
| 2.0 | E | 3 | 3 | 0 | 0 | 11 | 11 |
| 2.0 | F | 6 | 6 | 0 | 0 | 72 | 48 |
| 2.0 | G | 1 | 1 | 0 | 0 | 19 | 18 |
| 2.0 | K | 3 | 3 | 0 | 0 | 65 | 63 |
| 2.0 | L | 2 | 2 | 0 | 0 | 7 | 6 |
| 2.0 | O | 1 | 1 | 0 | 0 | 16 | 14 |
| 2.0 | Q | 1 | 1 | 0 | 0 | 140 | 107 |

The 221 locations comprise 215 with scoped examples, 1 with editorial context and 5 with remaining limitations.

## Previously limited locations with scoped examples

These examples apply to the stated processing paths. Preconditions and resource limits continue to apply. The normal reader retains its input budget.

- **PDF 1.7 §7.3.8.1 (1)** Transfer 64-bit stored ranges and lossless decoded windows, including an independently sized stream beyond four GiB. The caller budgets decoded bytes. This path requires a stable, clear, single-directory input, direct supported filters and bounded metadata. Ordinary page loading retains its limits.
- **PDF 1.7 §8.8.2 (18)** Check the allowed font kinds and aliases against each source and resource scope.
- **PDF 1.7 §8.8.2 (20)** Check direct and derived references to PDF procedure sets and report candidates as advice.
- **PDF 2.0 §3.15 (1-2)** Opt-in preflight rejects recognized deprecations and incomplete validation before returning a PDF 2.0 document or committing checked output. Preserve mandatory reading and crypt filter rules. Compatibility modes remain available.
- **PDF 2.0 §7.3.8.1 (1)** Transfer 64-bit stored ranges and lossless decoded windows, including an independently sized stream beyond four GiB. The caller budgets decoded bytes. This path requires a stable, clear, single-directory input, direct supported filters and bounded metadata. Ordinary page loading retains its limits.

## Remaining boundaries

- **PDF 1.7 §7.3.7 (20)** Check decoded Type names in identified private and marked property payloads. Scope-specific approvals and denials are decidable. Exact mode leaves prefix-only matches incomplete. Unknown private key roles and nonpublic records need the producer or registry.
- **PDF 1.7 §8.8.2 (19)** Checked extraction accepts a straight-line subset with unique listed Type 1 or TrueType BaseFont lookups. Unsupported or dynamic programs are refused. General runtime behavior cannot be established by the static reader.
- **PDF 1.7 §14.6.1 (6)** Match MP, DP, BMC and BDC tag bytes with exact, role-specific approvals or denials. Prefixes and local role maps cannot establish individual historical registration. Missing Adobe decisions remain external.
- **PDF 2.0 §7.3.7 (24)** Check decoded Type names in identified private and marked property payloads. Scope-specific approvals and denials are decidable. Exact mode leaves prefix-only matches incomplete. Unknown private key roles and nonpublic records need the producer or registry.
- **PDF 2.0 §7.7.4 (19)** Generated wrappers have independent random keys and a receipt bound to every output byte. The original source name must be declared accurately. Unrelated existing wrappers require external evidence for arbitrary derivations.
