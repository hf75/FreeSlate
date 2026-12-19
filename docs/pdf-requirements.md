# ISO 32000 individual review

The [location index](../catalog/format/pdf/locations.tsv) records lexical leads, table captions, EC3 markup and addendum pages. The [manual review](../catalog/format/pdf/review.tsv) uses one-based item numbers within each edition and clause. Its rule IDs refer to the [implementation register](../catalog/format/pdf/requirements.tsv). The [chapter report](pdf-chapters.md) checks those rules against actual passing tests.

A location can be a date, an editorial change or a cross-reference. A single sentence can also impose several independent conditions. Algorithms, figures and table rows can define behaviour without using a marker. These totals cannot measure the percentage of ISO requirements implemented.

An **example** links an explicitly reviewed behaviour to a test. **Aggregate** identifies an overarching obligation whose verification depends on other clauses. **Context** identifies wording, definitions, examples or references without an additional implementation decision at that location. **Replaced** preserves a deletion annotation or a term inside a deletion. **Limit** describes an actual restriction. **Open** records a specific gap. **Unreviewed** has no manual assignment. An example demonstrates the cases checked by that test.

## Review by chapter

| PDF | Chapter | Locations | Example | Aggregate | Context | Replaced | Limit | Open | Unreviewed |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| 1.7 | 1 | 1 | 0 | 0 | 1 | 0 | 0 | 0 | 0 |
| 1.7 | 2 | 6 | 0 | 6 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | 3 | 8 | 0 | 0 | 8 | 0 | 0 | 0 | 0 |
| 1.7 | 4 | 8 | 1 | 0 | 7 | 0 | 0 | 0 | 0 |
| 1.7 | 5 | 2 | 2 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | 7 | 1,466 | 1,406 | 9 | 49 | 0 | 2 | 0 | 0 |
| 1.7 | 8 | 1,779 | 1,719 | 1 | 56 | 0 | 3 | 0 | 0 |
| 1.7 | 9 | 738 | 723 | 0 | 15 | 0 | 0 | 0 | 0 |
| 1.7 | 10 | 274 | 251 | 1 | 22 | 0 | 0 | 0 | 0 |
| 1.7 | 11 | 463 | 452 | 0 | 11 | 0 | 0 | 0 | 0 |
| 1.7 | 12 | 2,209 | 2,168 | 18 | 23 | 0 | 0 | 0 | 0 |
| 1.7 | 13 | 993 | 964 | 0 | 29 | 0 | 0 | 0 | 0 |
| 1.7 | 14 | 1,289 | 1,182 | 44 | 62 | 0 | 1 | 0 | 0 |
| 1.7 | A | 2 | 2 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | B | 1 | 1 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | C | 17 | 15 | 2 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | D | 24 | 22 | 0 | 2 | 0 | 0 | 0 | 0 |
| 1.7 | E | 19 | 12 | 2 | 5 | 0 | 0 | 0 | 0 |
| 1.7 | F | 302 | 284 | 8 | 10 | 0 | 0 | 0 | 0 |
| 1.7 | G | 21 | 15 | 4 | 2 | 0 | 0 | 0 | 0 |
| 1.7 | H | 9 | 9 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | I | 17 | 17 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | J | 4 | 4 | 0 | 0 | 0 | 0 | 0 | 0 |
| 1.7 | L | 1 | 0 | 1 | 0 | 0 | 0 | 0 | 0 |
| **1.7** | **Total** | **9,653** | **9,249** | **96** | **302** | **0** | **6** | **0** | **0** |
| 2.0 | front | 3 | 0 | 0 | 2 | 1 | 0 | 0 | 0 |
| 2.0 | 1 | 1 | 0 | 0 | 1 | 0 | 0 | 0 | 0 |
| 2.0 | 2 | 18 | 0 | 0 | 15 | 3 | 0 | 0 | 0 |
| 2.0 | 3 | 25 | 1 | 0 | 14 | 8 | 2 | 0 | 0 |
| 2.0 | 4 | 24 | 21 | 0 | 1 | 2 | 0 | 0 | 0 |
| 2.0 | 6 | 20 | 6 | 9 | 5 | 0 | 0 | 0 | 0 |
| 2.0 | 7 | 1,853 | 1,595 | 15 | 90 | 150 | 3 | 0 | 0 |
| 2.0 | 8 | 1,880 | 1,755 | 2 | 51 | 72 | 0 | 0 | 0 |
| 2.0 | 9 | 840 | 769 | 5 | 15 | 51 | 0 | 0 | 0 |
| 2.0 | 10 | 267 | 239 | 0 | 15 | 13 | 0 | 0 | 0 |
| 2.0 | 11 | 456 | 445 | 0 | 9 | 2 | 0 | 0 | 0 |
| 2.0 | 12 | 2,876 | 2,704 | 16 | 51 | 105 | 0 | 0 | 0 |
| 2.0 | 13 | 1,399 | 1,345 | 0 | 17 | 37 | 0 | 0 | 0 |
| 2.0 | 14 | 1,610 | 1,386 | 50 | 74 | 100 | 0 | 0 | 0 |
| 2.0 | A | 8 | 5 | 0 | 0 | 3 | 0 | 0 | 0 |
| 2.0 | B | 1 | 1 | 0 | 0 | 0 | 0 | 0 | 0 |
| 2.0 | C | 16 | 10 | 0 | 6 | 0 | 0 | 0 | 0 |
| 2.0 | D | 34 | 26 | 0 | 1 | 7 | 0 | 0 | 0 |
| 2.0 | E | 23 | 13 | 3 | 4 | 3 | 0 | 0 | 0 |
| 2.0 | F | 296 | 283 | 6 | 4 | 3 | 0 | 0 | 0 |
| 2.0 | G | 16 | 13 | 1 | 2 | 0 | 0 | 0 | 0 |
| 2.0 | H | 35 | 26 | 0 | 3 | 6 | 0 | 0 | 0 |
| 2.0 | I | 17 | 17 | 0 | 0 | 0 | 0 | 0 | 0 |
| 2.0 | J | 34 | 34 | 0 | 0 | 0 | 0 | 0 | 0 |
| 2.0 | K | 14 | 11 | 3 | 0 | 0 | 0 | 0 | 0 |
| 2.0 | L | 22 | 13 | 2 | 4 | 3 | 0 | 0 | 0 |
| 2.0 | N | 4 | 4 | 0 | 0 | 0 | 0 | 0 | 0 |
| 2.0 | O | 40 | 33 | 1 | 4 | 2 | 0 | 0 | 0 |
| 2.0 | Q | 15 | 13 | 1 | 1 | 0 | 0 | 0 | 0 |
| 2.0 | references | 1 | 0 | 0 | 1 | 0 | 0 | 0 | 0 |
| **2.0** | **Total** | **11,848** | **10,768** | **114** | **390** | **571** | **5** | **0** | **0** |

## Reproduction

Run `python -B tools/PdfCheck/iso_locations.py --check` with the local source PDFs. It compares the original six marker counts with the existing page and clause indexes, identifies words inside deletion quadrilaterals, and checks all table identifiers. The additional vocabulary includes mandatory, forbidden, prohibited, recommended and permitted. Markup and replacement pages are individual leads. Read them together with the surrounding base text. Some changes span a whole paragraph. A geometric overlap alone does not determine the revised meaning.

Run `python -B tools/PdfCheck/iso_review.py --check` to verify the crosswalk without either PDF. The checker rejects overlapping ranges, absent locations, unknown rule IDs, unsupported editions and assignments that treat deleted markers as active evidence. Use `--pending 2.0 7.3.3` to list outstanding coordinates for one clause.
