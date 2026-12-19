# PDF fonts and text

These checks exercise FreeSlate as a PDF reader and renderer. File diagnostics are a separate role. The headings refer to ISO 32000-1:2008 and ISO 32000-2:2020 with Errata Collection 3. Locally installed fonts used as references are never copied into the test repository.

## Simple fonts

For the common simple-font encodings and metrics in 9.6, 9.8, 9.10 and Annex D, [simple_compare.py](../tools/PdfCheck/simple_compare.py) measures text and the difference between consecutive text origins through the actual PDF interpreter. The last origin comes from an extra glyph. The checks work in invisible rendering mode so that painting and clipping cannot influence the observations.

| Independent input | Observations | Differences |
|---|---:|---:|
| ReportLab 4.2.5 Standard, WinAnsi, MacRoman, MacExpert, Symbol and ZapfDingbats encodings | 1,536 slots | 0 |
| ReportLab widths, all fourteen standard fonts, selected by name | 3,140 advances | 0 |
| FontTools 4.63.0 legacy Adobe Glyph List | 4,281 names | 0 |
| Five local text fonts, WinAnsi, MacRoman and custom names | 1,120 + 1,040 + 16 glyph IDs | 0 |
| Five local symbolic fonts with a deliberately conflicting encoding | 890 glyph IDs | 0 |
| Horizontal metrics for those ten fonts | 3,066 advances | 0 |

The local files were Arial, Times New Roman, Courier New, Arial Narrow, Book Antiqua Bold, Symbol, Wingdings, Wingdings 2, Webdings and Marlett. The optional arguments after the result path are the local font paths. For the standard text encodings the comparison uses defined names with an unambiguous Unicode map or glyph name. Only names stored in the font count as custom names. FontTools generates placeholder identifiers when a format 3 post table contains no names. Those identifiers cannot be looked up by a PDF reader. A trial against those generated identifiers failed as expected. The final comparison reads real custom names from format 2.

[Simple-font fixtures](../tools/PdfCheck/test_simple_mappings.py) include conflicts between extraction and drawing, the four high bytes of the Microsoft symbol mapping, direct Macintosh mappings, all 16 additions or changes to PDF MacRoman, empty entries, explicit .notdef, mixed single and double byte or word tables and an unresolvable embedded glyph. See the [OpenType cmap layouts](https://learn.microsoft.com/en-us/typography/opentype/spec/cmap) and [Adobe Glyph List algorithm](https://github.com/adobe-type-tools/agl-specification/blob/master/README.md) for the corresponding tables and name conversion.

Substitutes come from the reader's local font index. Tests compare the actual glyph IDs and raster of a missing subset against a named substitute, also checking descriptor style selection and the PDF's explicit advance. Installed families and their coverage vary across hosts. A substitute cannot reconstruct the missing original outlines.
## Type 1 and multiple master instances

Both editions require an embedded multiple master instance to be an ordinary Type 1 snapshot (9.6.2.3). The reader additionally interprets live-weight programs as a recovery feature. Validation reports the latter and rejects spaces in an MMType1 instance name. Explicit PDF widths take priority. When the width must be recovered, hsbw and sbw inside a subroutine supply the calling glyph's metric. The components of a seac glyph have independent side bearings. See the [Adobe Type 1 Font Format](https://adobe-type-tools.github.io/font-tech-notes/pdfs/T1_SPEC.pdf) and [Technical Note 5015](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5015.Type1_Supp.pdf).

[Type 1 fixtures](../tools/PdfCheck/test_type1_programs.py) exercise literal arrays, renamed binary readers, encrypted and clear charstrings, mixed side bearings, non-axis-aligned font matrices, hint replacement, stem triples, counter control, flex, division, all five blend arities, recursion, underflow, truncated binary data, missing components and damaged-operator recovery. The interpreter retains continuous outlines. It does not execute embedded PostScript, apply grid fitting or run private OtherSubr procedures. Limits include 16 nested calls, 32,768 instructions and 262,144 path characters per glyph, and a 64 million instruction validation budget for Type 1 programs.

[type1_compare.py](../tools/PdfCheck/type1_compare.py) selects every glyph by its name in the 18 PFB files supplied with ReportLab 4.2.5. For this recovery test the PDFs have no Widths array. The checker measures the next origin and the move, line, cubic and close sequences of the actual SVG paths. It removes empty moves, duplicate line endpoints and the redundant line back to a closed start point on both sides. PyMuPDF 1.28.2 supplies the independent unhinted outlines and ordinary advances. Its advance API returned zero for the two multiple master programs. For those two only, the checker uses FreeType 2.13.2 directly via freetype-py 2.5.1 with unscaled, unhinted loads.

| Input | Glyphs | Endpoints and controls | Largest coordinate difference | Largest advance difference |
|---|---:|---:|---:|---:|
| 16 ordinary faces | 3,409 | 146,852 | 0.978 | 0.001 |
| 2 live-weight faces | 460 | 16,905 | 0.852 | 0.506 |

Values are per thousand units of text space, rounded up to three decimals. The comparison initially found 107 wrong advances on the two multiple master faces. After correcting propagation from subroutines, all 3,869 glyphs have the same normalized command sequence and zero differences beyond the 1.01 unit tolerance for integer rounding. The font programs only enter temporary local test PDFs. Only aggregate values and any mismatch identifiers enter the report.
## Type 3 programs

The rendering and diagnostic cases in [test_glyph_programs.py](../tools/PdfCheck/test_glyph_programs.py) follow 9.3.6 in both editions, 9.6.5 in PDF 1.7 and 9.6.4 in PDF 2.0. In particular mode 7 paints a Type 3 glyph in the first edition and suppresses it in the second. Mode 3 suppresses it in both. All eight modes keep advances and none adds a text clip. A d1 glyph ignores colour and transparency settings. Mask images are allowed. Non-mask images are forbidden. The raster cache uses the resolved device-dependent path and fill rule, with an independent paint, clip and placement for every invocation. It holds at most 65,536 entries with at most eight million path characters per replay.

For the six original pages emitted by the test module, compare.py ran at 96, 144 and 288 dpi. All 18 pages have the same extracted text as MuPDF. The mean ink match between native output and the generated HTML in Chrome was 99.982%, 100% and 100% respectively. At 144 dpi MuPDF matched both rendered modes pages at 90.98% and 100%, Poppler at 98.27% and 88.13%. Their results differ with respect to mode 7. Both references used the invoking form's local XObject for a font without Resources in a nested form. The page has a different XObject with the same name. The PDF specifies the page dictionary in this case. The FreeSlate result follows the page and the measured matches are only 42.86% and 43.94%. With Resources on the font both reference matches are 100%. The fixture checks the expected colours directly.

Validation checks metrics even for unused and shared glyphs, and parses unused procedures separately. The geometry checks track explicit stroke settings, solid line edges, fill paths, cubic extrema, transforms, rectangular clip extents, unmasked images and all-zero unknown font bounds. They are conservative checks, not a proof of the exact bounds of arbitrary artwork, e.g. a nested form, an irregular clip, a dashed curve, image coverage through a mask or mutually cancelling contours.

In the 6,512-file comparison the additional metric check flagged 48 existing files, all already carrying other findings. [An independent pypdf 6.13.2 check](../tools/PdfCheck/type3_metrics.py) confirms all 138 affected streams. They have 16,066 explicit Differences aliases for /g0 whose Widths entries are zero but the shared CharProc declares a nonzero horizontal metric. The report groups repeated codes per glyph. There were no additional incomplete files and no loss of examined pages.

## CID mappings

For both editions the reader distinguishes a character code, the CID it denotes, a replacement CID for drawing and the result of extracting text. A local mapping takes precedence over its base. An ordinary inherited mapping can still win over a notdef entry. Missing glyphs in a subset may trigger a replacement without relabelling extracted text. The validator checks collections, code spaces, base references, syntax and the glyph range even for unused encodings. It compares Registry and Ordering independently from the supplement. The [Adobe CIDFont and CMap specification](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5014.CIDFont_Spec.pdf) describes the two mappings. [Original fixtures](../tools/PdfCheck/test_cid_maps.py) include a three-level hierarchy, conflicting Unicode mappings, malformed blocks, multi-byte codes, vertical metrics and an out-of-range GID in an unused mapping.

The [table generator](../tools/PdfCheck/generate_cmaps.py) consumes [Adobe CMap resources](https://github.com/adobe-type-tools/cmap-resources) and [reverse tables for PDF](https://github.com/adobe-type-tools/mapping-resources-pdf). [cmap_compare.py](../tools/PdfCheck/cmap_compare.py) uses the separate cid2code tables for GB1, CNS1, Japan1, Korea1 and [KR](https://github.com/adobe-type-tools/Adobe-KR). It checks each explicit assignment in the selected columns, including vertical overrides. All 901,451 codes in 62 maps matched. These are 59 predefined CJK names and three additional horizontal UniAKR mappings understood by the reader. Identity-H and Identity-V are separate algorithms. The reference data uses commits f5cf3bca7fdfeaceb77aa82847e974f2306c20b4 and 2dd5e53fb74a01718b9dfd448a0d1cce6fff2aa5 respectively. No network connection is needed for document processing.

[vertical_compare.py](../tools/PdfCheck/vertical_compare.py) reads OpenType vert substitutions with FontTools 4.63.0. It compares actual glyph indices in PDFs using four local variable Noto Sans families. The 456 JP, 462 SC, 446 TC and 462 KR checks cover horizontal and vertical variants in the CJK punctuation, kana and full-width blocks. Initially each face missed the two Hangul tone marks U+302E and U+302F. Suppressing dotted circle insertion for a single CID fixed all eight differences. This test assumes those particular local faces. Substitution cannot reproduce an unavailable font exactly. Embedded glyph IDs remain authoritative.

Across 6,512 PDFs the change adds four pieces of advice on one older document without changing outcomes. In ISO 32000-1, 9.7.4.2 requires an explicit CIDToGIDMap for an embedded Type 2 descendant while Table 117 gives Identity as the default. FreeSlate reads that default and reports the omission as advice for 1.x. In PDF 2.0 Table 115 also requires the entry and omission is a file error. The cross-check found four embedded Type 2 descendants missing this entry in the local 2002 T.801 edition. No other diagnostic codes changed. The reader bounds inherited stream chains to eight levels and distinguishes sparse glyph maps from W and W2 run syntax.

## Embedded programs and metric checks

The same [fixtures](../tools/PdfCheck/test_programs.py) exercise PDF 1.7 section 9.6.4 and PDF 2.0 section 9.9.2 for subsets, plus sections 9.2.4 and 9.5–9.9 in both editions. The PDF 2.0 family test pairs an unused valid program with an equal-length damaged program in each of five declarations. It covers Type 1, TrueType, name-keyed and CID-keyed compact programs and OpenType. It checks the PDF bindings and readable outlines. Full validation of the external formats goes beyond this test. The processor uses PDF advances for positioning. Independently, the validator follows the font program's own metrics and checks the dictionary, including unused fonts and idle glyphs. It accepts a one-unit difference in thousandths of the em for rounding and truncation. That tolerance is an implementation choice. Zero-length slots retained in an identity-indexed TrueType subset need particular care. An empty record with zero advance and no other presence information can be a hole. A shown glyph still triggers the metric check.

For compact fonts, the byte reader checks header and INDEX boundaries, the single-font requirement, names, character sets, encodings, CID selection, Font DICT references, the private dictionaries, global and local subroutines, arithmetic and stack operations, stem masks and Type 2 operator arities. Widths come from the selected private dictionary and the first width-consuming operator. This also supplies the advances of the temporary in-memory OpenType wrapper. See [Adobe TN 5176](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5176.CFF.pdf) and [TN 5177](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5177.Type2.pdf). The validator bounds calls to 10 levels and work to 65,536 tokens per glyph and 32 million per compact program. It uses a fixed random value for reproducibility.

For sfnt programs the checks cover directory bounds, overlap and alignment, required tables for each PDF outline format, [glyph locations](https://learn.microsoft.com/en-us/typography/opentype/spec/loca), [contours and compound glyphs](https://learn.microsoft.com/en-us/typography/opentype/spec/glyf), [character maps](https://learn.microsoft.com/en-us/typography/opentype/spec/cmap) and [horizontal metric runs](https://learn.microsoft.com/en-us/typography/opentype/spec/hmtx). A reduced OpenType wrapper with only CFF and cmap can still supply its outlines and widths. The validator checks the embedded program form and takes vertical positioning from PDF. Font descriptor checks cover required entries and exceptions, flags, family, style, a [BCP 47 syntax check](https://www.rfc-editor.org/rfc/rfc5646#section-2.1), marked subsets and glyph inventory. In 2.0 subset-tag uniqueness is scoped to the same original face. Two copies of the same decoded program with the same name are recognised as one subset.

This is a PDF reader and validator. It does not interpret TrueType hint bytecode, assert that a removed table was present in the original font, certify OS font installation, certify licensing rights or check all layout, checksum, variation and feature tables outside these PDF checks. CFF2 is outside the CFF1 validation path. Program inspection is bounded at 64 MiB apiece, 256 MiB aggregate including repeated simple TrueType bindings, and eight million glyphs. Program-limit failures do not count as successful checks.

### Independent outline measurements

[program_compare.py](../tools/PdfCheck/program_compare.py) compares unhinted paths in font units against FontTools 4.63.0 directly, with no Unicode extraction in either path. For each contour it expands implied quadratic on-curve points and compares directed control points, allowing cyclic changes of start point and 0.051 units for one-decimal serialization. It independently checks hmtx against the actual advances and the calculated Type 2 widths. Each OpenType CFF program was also loaded as a raw PDF CFF stream.

| Face | Version | Glyph checks | Points | Differences |
|---|---|---:|---:|---:|
| [Source Code Pro Bold](https://github.com/adobe-fonts/source-code-pro/tree/release/OTF) | 2.042 | 3,136 | 86,648 | 0 |
| [Source Han Sans JP Regular](https://github.com/adobe-fonts/source-han-sans/tree/release/SubsetOTF/JP) | 2.005 | 35,888 | 3,291,522 | 0 |
| [Source Sans 3 Regular](https://github.com/adobe-fonts/source-sans/tree/release/OTF) | 3.052 | 4,956 | 154,446 | 0 |
| [Source Serif 4 Italic](https://github.com/adobe-fonts/source-serif/tree/release/OTF) | 4.005 | 2,186 | 90,050 | 0 |
| Arial | 7.07 | 4,652 | 186,554 | 0 |
| Times New Roman Italic | 7.13 | 3,624 | 229,072 | 0 |
| Calibri Bold | 6.27 | 7,048 | 815,876 | 0 |
| Consolas | 7.01 | 3,031 | 145,768 | 0 |
| Total | | 64,521 | 4,999,936 | 0 |

An initial comparison differed on 29 composite glyph origins. The FontTools pen omitted the top-level side-bearing offset for composites. The comparison now obtains the offset from the component selected by USE_MY_METRICS, recursively. FreeType's unscaled, unhinted outlines independently confirmed all 1,677 affected TrueType points. Only counts, versions, hashes and any mismatch identifiers enter the retained comparison. The four local Windows fonts remain on the host.

### Corpus diagnostics

[program_audit.py](../tools/PdfCheck/program_audit.py) uses PyMuPDF 1.28.2, FontTools 4.63.0 and ReportLab 4.2.5 to reopen the PDFs and inspect each reported object. The first implementation overreported default advances on empty slots. Distinguishing unused holes from shown glyphs reduced the affected file count for CID widths from 2,512 to 1,248. The independent recheck confirmed all 16,351 reported facts in 5,800 PDFs, with no unresolved differences. It verifies those specific findings and does not search for false negatives.

| Finding | Reported objects |
|---|---:|
| TrueType cmap inconsistent with its PDF font kind | 5,939 |
| Positive Descent | 4,152 |
| Simple program advance disagreement, including 4,002 declared zero widths | 4,009 |
| CID program advance disagreement, including 431 declared zero widths | 1,856 |
| Subset tag reused for distinct programs or faces | 262 |
| sfnt table or glyph structure | 109 |
| CIDSet mismatch | 19 |
| FontWeight outside the enumerated values | 4 |
| Missing simple metrics | 1 |

Against the CID milestone, the same 6,512 files and page counts were examined. The new rules changed 2,839 earlier no-finding results into files with reported violations. There were 364 files with no detected violation, 6,144 with violations and four incomplete-only results. No file became newly incomplete. The retained comparison includes old FreeSlate exports, including files with a positive Descent and a TrueType cmap retained for CIDFontType2. A new exporter does not change those historical inputs.
## Text extraction and replacement

The reader distinguishes authored Unicode maps, glyph names, collection mappings, inverted embedded maps, recovery and unresolved codes. It keeps source code length, character code, outline ID, text and position separate. An invalid ToUnicode stream cannot change the font's character boundaries. Standard mapping, best-effort recovery and unresolvable characters remain distinguishable. Width zero and negative displacement do not imply missing metrics.

The interpreter reverses code units in the sense of PDF source codes per individual show string. Combining sequences, supplementary characters and ligatures from one code stay intact. Physical glyph positions do not move. Consecutive structure replacements are joined, explicit line endings are preserved and expansions have word boundaries. Artifact content, optional visibility, forms and patterned paint are separate from logical order. The fixtures cover both editions, all four text-show operators and per-stream MCID reuse.

Run `python -B tools/PdfCheck/extraction_compare.py --out artifacts/pdf/flow-extraction.json --external artifacts/fidelity/docx/external` with the matching release CLI. The comparison used PyMuPDF 1.28.2 and pypdf 6.13.2. Ten ordinary mappings per reader agreed, including supplementary-plane, combining and multi-code-point outputs. All ten ActualText cases agreed for FreeSlate and MuPDF. pypdf returned the mapped text in all ten. Both other readers returned paint order on the ten ReversedChars probes. FreeSlate returned the expected order for all 30 cases.

A second implementation reads pypdf operations, Identity-H codes and CMap data for two previous exports. It applies the specified reversal and substitution per string and compares the text after removing line separators. All 58 pages and 85,935 resulting characters matched, from 62,170 show strings, 82,302 codes, 3,878 reversed spans and 41,976 replacements. The same 58 pages were independently identified as containing an interior space in a reversed show string (2,744 occurrences). This checks authored order, not an inference about the language or author's intended reading.

All 6,512 corpus outcomes were unchanged from the font program pass. Additional file findings covered those two documents, one non-Span ActualText in a figure, CMap domain violations in 13 files, prefix overlap in two and a ToUnicode code length error in one. The EC3 sample contains single-byte sources under a two-byte codespace. Reading remains tolerant. No private text or licensed document content is included in the comparison output.


## Class metrics, code recovery and text state

[CID descriptor checks](../tools/PdfCheck/test_cid_classes.py) accept partial FD entries before or after their parent font, check class names in the named collections and prevent class overrides from injecting a different program. The Style dictionary's 12-byte Panose value, when given, is compared with the two family-class bytes and ten classification bytes in the embedded [OpenType OS/2 fields](https://learn.microsoft.com/en-us/typography/opentype/spec/os2). Type 3 name agreement in PDF 2.0 follows the corrected descriptor rule. The mapping examples also check how many bytes remain after an invalid prefix, the fallback through a replacement CID and the resulting advance.

[Text state tests](../tools/PdfCheck/test_text_effects.py) check escaped literal strings before multibyte decoding, distinct text and text-line matrices across saved state, percentage scaling, text colours and the time when accumulated glyphs change the clip.
## Annex D encoding and shape checks

[The encoding table comparison](../tools/PdfCheck/annex_encodings.py) reads D.2 through D.6 from the two locally indexed editions with PyMuPDF. It checks all 229 named Latin characters, the three presentation encoding columns and their aliases, and all 256 decimal, hexadecimal and octal entries in D.3. The 229 character mappings agree with the Adobe Glyph List in FontTools. The other three valid bytes are tab, line feed and carriage return. The two base texts print U+0017 for unused decimal 22. EC3 issue 285 corrects the label to U+0016. Both remain invalid for a PDFDocEncoding text string. Issues 461 and 562 clarify the minus sign, accents and control labels.

[Rendering tests](../tools/PdfCheck/test_font_annex.py) cover all six vectors in both editions. Each checks a digest of every extracted string and samples actual ink in each occupied nonspace cell. ReportLab 4.2.5 and FontTools 4.63.0 reproduce the digests. The extra 14 ZapfDingbats positions at 80 through 8D hexadecimal come from the compatibility repertoire. They are counted separately from the 188 names in D.6. A separate form places each of the 24 invalid text bytes in its own object and checks the reported owner.

[Replacement glyphs](../src/FreeSlate/Pdf/FontVariants.cs) resolve the 29 private Symbol pieces via the installed Symbol character map when available. They can otherwise use Unicode mathematical construction pieces. For the 115 private expert names, the selected face can supply OpenType forms or a scaled or shifted approximation. The tests on Windows used Helvetica and Courier substitutes and included Differences, conflicting ToUnicode text and supplied font programs. Shape quality depends on installed fonts. The tests check positioning and legibility at the sampled size without assuming an exact match to the original typeface.
## Text state and character selection

[Text controls](../tools/PdfCheck/test_text_contracts.py) exercise all eight rendering modes at size zero in PDF 2.0. They look both for a stray mark and for a change to the clipping path as seen by later graphics. Character and word spacing remain active. A negative size reverses both axes. Restoring a saved mode with Q cannot end clipping before ET. A PDF 1.7 explicit procedure set list needs Text even for a text state operator outside BT. In PDF 2.0 the list is deprecated. Literal parentheses in text-showing operands follow the edition-specific rules, including EC3 issue 550.

[Binding examples](../tools/PdfCheck/test_cid_binding.py) cover two kinds of descendant fonts, a shared object simultaneously bound at the wrong level, a graphics state and AcroForm defaults. They compare split, combined and empty show strings at the pixel level. The spacing tests distinguish the space character code from a byte inside a two- or three-byte code.

## Simple fonts and descriptors

[Descriptor checks](../tools/PdfCheck/test_font_owners.py) distinguish indirect PDF 1.x descriptors from the direct or indirect forms allowed by PDF 2.0 EC3 issue 106 in Tables 109, 110 and 115. A Type 0 font leaves the descriptor to its descendant. Tagged Type 3 fonts still need a descriptor. The saved field test uses MuPDF to follow the generated font reference, its indirect widths and its descriptor, and to read back the entered text. [Additional controls](../tools/PdfCheck/test_font_policies.py) include indirect null program entries, a Type 3 glyph with an explicitly empty name and an unassigned code. The revised writer emits indirect widths for widget fallback fonts, the XFA default resource and the cover of an encrypted payload.

`PdfTrueTypeName.Choose(faceBytes, hostFaceName)` reads [OpenType name ID 6](https://learn.microsoft.com/en-us/typography/opentype/spec/name) from a standalone sfnt. It prefers a US English Windows entry, then Unicode, Windows and other recognized records. For an absent or unusable PostScript name it strips spaces from a system face name supplied by the caller. A file cannot prove the identity of a font previously installed on its producer. Validation compares supported name records with the actual PDF BaseFont, allowing a PDF subset prefix. A mismatch is an error under 1.7 and advice under 2.0. [Subset probes](../tools/PdfCheck/test_font_policies.py) check the missing glyph convention against explicit [post names](https://learn.microsoft.com/en-us/typography/opentype/spec/post), including version 2.5 offsets. GID 0 remains the missing glyph in the absence of a naming array.

[Independent comparison](../tools/PdfCheck/true_type_name_compare.py) with FontTools 4.63.0 gave matching PostScript names for all 393 distinct local TrueType files, 345 installed and 48 in the editor font tree. No font needed the host fallback in that comparison. [Synthetic cases](../tools/PdfCheck/test_true_type_names.py) cover naming table versions 0 and 1, missing, invalid and conflicting platform entries, names supplied by a caller and the 63-character boundary. The comparison covers the available static faces. It does not derive new instance names for variable font axes.

```powershell
python -B tools/PdfCheck/true_type_name_compare.py artifacts/pdf/face-names.json C:/Windows/Fonts src/FreeSlate.Editor/Fonts
```

## Collections, descriptors and mapping changes

[Composite tests](../tools/PdfCheck/test_cid_precedence.py) exercise the registry convention for new PDF 2.0 collections, fractional default widths, duplicate width entries and inherited encoding maps. PDF 2.0 uses the first horizontal width when ranges overlap. The same precedence is used for overlapping vertical groups as a recovery choice. The older reader retains the last assignment. The parser resolves map chains iteratively and checks the order, declared counts, permitted operators and inherited entries against the [Adobe CMap specification](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5014.CIDFont_Spec.pdf#page=71). A 1,025-level map chain, local vertical mode and a cycle have separate controls. An issuer prefix that is absent from the local public listing is an advisory result.

[Descriptor tests](../tools/PdfCheck/test_descriptor_corrections.py) cover the updated descent, weight and missing-width rules. ForceBold slightly thickens small filled glyphs. The size threshold and taper are raster choices. Spacing and clipping outlines stay unchanged. [Descriptor lookup](../tools/PdfCheck/test_descriptor_lookup.py) accepts a font object or a page and resource name. A caller can select the relevant CID class by name. Its supplied metrics override individual defaults without being applied to other classes. No class is inferred from a language guess. For older files that omit all four standard width and descriptor entries, the 14 standard faces have individual metrics. [Independent AFM comparison](../tools/PdfCheck/standard_metric_compare.py) with the local Adobe files read by Matplotlib matched 118 values including the names. The check omits absent optional metrics in the two symbolic faces.

[EC3 Table 125a](https://pdf-issues.pdfa.org/32000-2-2020/clause09.html) makes four optional ToUnicode dictionary entries relevant in PDF 2.0. [Tests](../tools/PdfCheck/test_unicode_declarations.py) compare them with the program, including indirect values and constructed collection dictionaries. A conflicting dictionary does not replace the extracted sequences. Each override is compared with the mapping of its immediate parent, including inherited changes. The two Identity encodings do not determine the Unicode collection. [Mixed ranges](../tools/PdfCheck/test_unicode_ranges.py) use all four source lengths in one show operation, including the code 0xffffffff, supplementary characters, sequences of multiple scalars and the last permissible sequential increment.

## Font use and hint tables

The [widget writer](../src/FreeSlate/Pdf/FontGrant.cs) separates displaying an existing value from composing a new one. It looks for an explicit editable or installable indication from a complete, supported [OS/2 fsType record](https://learn.microsoft.com/en-us/typography/opentype/spec/os2#fstype). Fonts with absent or restricted editing information are replaced for new widget text. Local fallback outlines need a suitable subsetting indication. A bundled copy of Roboto Regular is available when a selected local face cannot supply those outlines. A new value may therefore have different glyphs and metrics. The writer does not change font flags or attempt to infer private agreements. Review separate licences before supplying a font. [Form probes](../tools/PdfCheck/test_font_grants.py) check the existing glyphs, the saved references and character codes, the new Type 3 resource, and the reopened text in both readers. PDF 2.0 embedding advice depends on the text rendering mode used to show characters.

[TrueType probes](../tools/PdfCheck/test_true_type_tables.py) check push lengths, direct [instruction dependencies](https://learn.microsoft.com/en-us/typography/opentype/spec/tt_instructions) from glyphs and the control program, and the distinction between opcode and operand bytes. The validator scans bytecode without running it. It reports a missing reference beyond a control-flow boundary as advice. It cannot infer all original tables from the subset. With a caller-identified original face, `PdfDocument.MissingOriginalTrueTypeTables` or `PdfCheck font-retention file.pdf stream-number source.ttf` compares presence of the nine required tags across the two directories. Rewriting table contents is permitted. Selecting the correct original is the caller's responsibility. The API does not expose the embedded font program. Vertical layout uses the PDF metrics even when the font supplies different vhea and vmtx values.

[Type 1 fixed-portion tests](../tools/PdfCheck/test_type_one_tail.py) cover an omitted trailer, a filtered program, whitespace between digits, additional trailer data, incorrect digit counts and token boundaries. An omitted fixed portion uses a shared [Type 1 trailer](https://adobe-type-tools.github.io/font-tech-notes/pdfs/T1_SPEC.pdf#page=20), outside the bounded encrypted slice. Rendering ignores Type 1 and [CFF PaintType](https://adobe-type-tools.github.io/font-tech-notes/pdfs/5176.CFF.pdf#page=15) in favour of the PDF fill and stroke modes. The regression compares the rendered bytes for both paint values and both modes.

## Font diagnostics on the full input set

The repeat after chapter 9 covered 6,512 files, 26,924 pages and 1,770,680 objects. Coverage and completion were unchanged at 6,491 files with all enabled checks finished. Eight files moved from no detected violations to a violation. This leaves 356 with no detected violations, 6,151 with errors and five incomplete without an error. Some files with errors have incomplete checks as well.

Against the checkpoint after 7.12, additional TrueType naming findings occurred on 137 files, additional descriptor metric findings on six and additional table findings on two. The counts overlap. Three programs in those two files call hint functions without a program defining them. After recording that finding, FreeSlate continues to inspect the other tables and metrics.

The [independent recheck](../tools/PdfCheck/program_audit.py) used PyMuPDF 1.28.2, FontTools 4.63.0 and ReportLab 4.2.5. All 16,443 selected findings in 5,808 files had corroborating evidence, including 212 name findings, 96 table findings, 3,974 simple widths and 1,829 CID widths. This recheck starts with reported findings. It cannot count missed defects. The static hint analysis does not execute TrueType programs or prove which paths run on a particular device.
