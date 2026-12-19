# PDF document interchange

The source locators, applicable editions and regression methods are indexed in
the PDF evidence catalog. The notes here describe the implementation and its
test boundaries. The examples exercise synthetic data and local round trips.

## Procedure sets and metadata (14.2 to 14.5)

- `test_declared_sets.py` distinguishes omitted, explicitly empty and populated
  resources. Each content program uses its own declarations. Text operations
  need Text, graphics operators need PDF and images choose their category from
  the decoded colour space or mask. When a JPX stream supplies a colour space
  internally the declaration check can establish only that an image category
  is present. PostScript raster comparison verifies local rendering even with
  declaration errors. The scanned-page writer emits the legacy sets for PDF
  1.7 and omits the deprecated entry for PDF 2.0.
- `test_metadata_contexts.py` checks named property-list ownership, conflicting
  placement advice and preservation of existing creation dates. It reopens
  edits with a separate PDF reader and parses the XMP to compare clocks. The
  edit path resolves indirect null entries before updating Info or deciding
  whether a legacy field exists. The writer does not guess which conflicting
  creation date is authoritative.
- The file-identifier cases cover stable document identity across incremental
  edits, revision identity updates, missing or malformed identifiers and ID
  mismatches in referenced files. The PieceInfo cases compare modification
  dates with their time zones, retain private objects and advise on names for
  new PDF 2.0 entries. Naming checks do not certify registration.

## Marked content (14.6)

`test_marked_tags.py` combines point and sequence operators, logical roles
and the corrected standard tag table. An undeclared private name or changing
extension property type receives advice. A producer can define a small union of
types. Content arrays retain open marks within a page, while forms and pages
have independent scopes. The PDF 2.0 cases exercise crossings with compatibility
sections and saved graphics state, alongside valid nesting inside text.
`test_program_marks.py` covers the separate PDF 1.7 clipping membership rules.

## Structure hierarchy and namespaces (14.7)

`test_structure_depth.py` compares both editions against a separate strict
reader. A 2,049-element chain alternates indirect elements, direct arrays and
indirect arrays. The structural preorder, reverse index, identifier binding,
logical text and inherited writing mode survive the traversal. Visits still
have aggregate budgets. `PdfDocument.StructurePreorder()` exposes every node,
its depth and parent index. For a tree deeper than 96 levels, `inspect` retains
a bounded nested preview, sets `StructureTruncated` and emits all nodes in
`FlatStructure`. The latter stores each edge once through its parent index.
Shallow trees keep their ordinary nested representation.

`test_structure_hierarchy.py` distinguishes optional null-valued entries,
illegal null array elements and legal sparse parent slots. It covers required
parent and page references, dictionary types and role-map cycles.
`test_structure_names.py` checks schema identifiers and references without
opening schema locations. An NSO identifier matching a standard attribute
owner name uses that owner's type rules and precedence. SourceOwner and
SourceNamespace preserve the authored form.

### Pronunciation hints (14.7.2 and 14.9.6)

`test_structure_lexicons.py` exercises embedded
[W3C PLS 1.0](https://www.w3.org/TR/pronunciation-lexicon/) resources. The
assistive API preserves explicit Phoneme ranges and returns matched IPA and
private alphabet forms or plain-text aliases. It compares exact graphemes and
word boundaries within compatible language runs, in document order, honoring
a preferred pronunciation inside a lexicon. A consumer chooses how to speak
the returned ranges. It does not recursively expand aliases or infer grammatical
roles from the surrounding text.

The bounded XML reader checks the local PLS vocabulary, mandatory attributes,
entry structure and preference flags. It uses XML 1.0, disables DTD processing
and never resolves external schema or lexicon locations. The checks do not
certify the full W3C grammar or phonetic accuracy. The combined embedded byte
budget is 8 MB and the lookup index permits a million distinct prefix edges.

### Structure content and incremental edits (14.7.4 to 14.7.6)

`test_structure_items.py` distinguishes whole-object references from structural
sequences within a form. Repeated paintings of a whole object on one page
share an OBJR. Different pages require separate references. For reused forms,
the marked sequences around their calls must carry the associations. MCIDs
remain local to their page program or stream. The PDF 2.0 reverse index can
contain an explicit null slot for nonstructural content.

`PdfRevisionEdit.Structure` targets existing indirect elements. The
`test_structure_revision.py` cases edit semantic strings and property lists,
bind existing complete page sequences, create and split the ParentTree, fill
unused slots and consume the next-key counter only for newly allocated page
entries. The writer does not create missing BDC or EMC instructions or infer
the intended structural role of a page region. It rejects ambiguous, nested
or overlapping bindings before writing. Independent readers check the
incremental files. Signed revisions, usage rights, restricted and owner
permissions and no-op copies have separate controls.

## 14.7.5 and 14.7.6, attributes and revisions

`test_structure_attribute_edits.py` reads the saved revisions through pypdf
and checks effective user properties in the logical tree. It exercises
conversion of a single owner dictionary to and from an array, removal of
empty entries, retention of revision markers and masking an inherited
class property with an explicit empty list. A legacy element acquires a
revision on its first edit. A PDF 2.0 edit advances an existing revision
but leaves an absent one absent. Unknown owners survive unrelated edits.
The reader separates stream control entries from the owner's semantic
attributes and reserves NS as an attribute selector in PDF 2.0.

## 14.8.1 to 14.8.3, content, order and reflow

`test_structure_artifacts.py` distinguishes the Marked claim, the artifact
marker and the effective role in a namespace. It checks legacy and PDF 2.0
pagination subtypes, generic and property-bearing markers, unrepresented
artifacts and mapped Artifact elements. PDF 2.0 supplementary private-use
characters and optional mappings receive advice. The required mapping
checks remain separate. `test_structure_order.py` checks both orders of two
MCIDs, with the logical sequence varied independently. The PDF 2.0 order
comparison is local to the same content program. Its advice leaves the
visual and authored sequences intact. A marked placeholder and adjacent
annotation are separate positions in the tree.

`PdfStructureStyle.Reflow` packs shaped runs into lines among measured
blocks and side floats. It accepts columns of one area or a sequence of
reference areas in reading order. Break offsets are cumulative advances
within a run. Their linguistic suitability, along with text shaping, is
supplied by the caller. A fragment retains its source index, advance offset,
area, line, baseline and three rectangles. An indivisible overwide item or
excess content in the final area remains accessible with `Overset` set.
`test_structure_reflow.py` checks all eight progressions, paragraph
continuation, changes in area width, block spacing, justification, floats,
explicit breaks, overflow and malformed break lists.

## Standard structure types, 14.8.4

`test_structure_semantics.py` and `test_structure_context.py` exercise
namespace-aware nesting, headings and section boundaries, accessible
reference targets for notes and the placement of PDF 2.0 FENote. The
validation distinguishes broken local references from advisory findings
where an author's intent cannot be inferred. Explicit changes of line are
tracked inside a Ruby component and across the marked contents of a Link.
A single link annotation with valid quadrilaterals can describe several
lines. Geometric shifts alone cannot distinguish a new line from a shift
inside the current one and remain advisory. The PDF 2.0 cases include
EC3 issue 133. An unbreakable group in measured reflow keeps its components
together even when a caller offers an internal break.

`test_structure_illustrations.py` checks mapped roles, the legacy clipping
marker and its ordering, and mixed illustration content. The logical table
grid retains the identities of rows and cells on a sequence of pages.
`PdfStructureTable.Paginate` uses shared tracks, keeps spanning row groups
together and repeats header and footer rows where they do not straddle
body cells. A row group too large for the available area is flagged as
overset. `test_structure_pagination.py` checks splitting, repetition,
spans and display order for grouped and ungrouped rows.

## Layout attributes, 14.8.5 through 14.8.5.4.7

`test_structure_layout_scope.py` exercises the format-specific owners
of both editions, EC3 CSS level corrections, class precedence, additional
keys and placement-sensitive restrictions. Local usage is checked with
the enclosing style available. Inheritable keys can pass through an
ancestor which makes no use of them. A legacy single-page Figure or Table
requires a BBox when it encloses painted material. A page split, a linked
placeholder and actual text or graphics have separate controls. Untagged
page content is independent of these structure checks.

`PdfStructureStyle.Paint` accepts the current text fill, background,
stroke width, scale and device hairline. Its ordered SVG layers cover
backgrounds, borders and decorations of measured content. Text glyphs
and illustrations are supplied separately. `test_structure_painting.py`
checks SVG geometry and independently rasterizes the solid and double
border sample. Shared text decoration across differently formatted runs
stops at a nested block or an illustration. Relief depends on the backdrop
as well as the resolved border colour.

`test_structure_ruby.py` checks the different alignments of RB and RT,
line-edge spacing, use of RP in inline and warichu comments, and metric
selection for vertical glyphs. `PdfStructureStyle.Ruby` takes the shaped
units in tree order. Its result exposes the component rectangles and a
single measured run for `Reflow`. Language-specific shaping, vertical
glyph availability, alignment baselines and legal warichu break points
come from the caller. The measurer can choose the most balanced of the
supplied boundaries or use one explicitly selected by the caller.

`test_structure_extents.py` checks the union of transformed graphic boxes
after rectangular clipping, automatic and explicit extents, table track
maxima, both cell alignments, text positioning and line-height handling.
`PdfStructureGraphic.Extent` accepts the graphic bounds in the same display
coordinate system. For a side illustration, the optional `FloatBaseline`
measurement ties the after edge to the adjoining line. The final block
of a flow discards its trailing spacing, including a terminal float.

## Role attributes and domain namespaces, 14.8.5.5 through 14.8.6

`test_structure_role_attributes.py` covers explicit list labels, Turkish
and Azeri casing, unknown numbering, binary continuation IDs, suggested
grouping of printed radio buttons and local artifact properties. EC3 issue
346 fixes the inheritance of continuation and artifact keys. Inline and
Pagination are meaningful contexts for structure artifact subtypes. This
is a separate recommendation from the marked-content property list.

The table reader processes logical cell tracks before mapping them into
page coordinates. For an explicitly associated header, a reference to
another header can establish that the latter is more general. The reader
checks this ordering transitively and independently for both axes.
Geometric distance alone is insufficient to infer semantic specificity.
`test_structure_domain_namespaces.py` distinguishes two explicit
namespaces and the global map for the same authored type. A role mapping
out of MathML retains the checks on the authored math wrapper and
attribute namespaces in EC3 issues 72 and 719. These checks cover PDF
structure and namespace ownership. They do not validate the formula
against an external MathML schema.

## Accessibility, 14.9

`test_structure_language_ranges.py` exercises both editions of the
catalog, structure and unnumbered Span language hierarchy. Usage language
can select an optional layer without choosing a voice for its contents.
Identifiers differing only in case coalesce across contiguous text.
An explicitly unknown language remains distinct from non-linguistic
content. Unicode escapes can change part of an alternate description,
replacement, expansion or annotation label.

For a separate widget the structure reader follows the terminal field,
including an unambiguous single-child association with no explicit
Parent. It takes the alternate name from TU and preserves the language
ranges without reading the field value. The tests cover unlabelled
widgets with Contents, an authored label taking precedence, a masked
password field and an old Sound description without playback. The
EC3 controls exercise a replacement on a PDF 2.0 artifact, adjacent
character substitutions and restoration of a missing space.

## Web Capture, 14.10

`PdfRevisionEdit.Captures` records completed conversions of supplied
material. The input specifies existing pages in original addition order
or existing image XObjects. Original resource and text bytes feed the
legacy identifiers. They are never used as instructions to retrieve
URLs or convert HTML. A conversion session can reserve destination
and field names with `BeginCaptureNames` before emitting new items.
The session checks generated names against the document and earlier
reservations without renaming existing links.

`test_capture_revision.py` combines independent byte and pixel checks
with reads of the appended revision. It covers shared keys in both
directories, a split and removal, unchanged unrelated entries, repeated
image placements through forms, scalar and parallel image counts and
a tree with 96 aliases. Refused changes include mismatched origin IDs,
a duplicate page or image, malformed request data, restricted users,
signed files and usage-rights signatures. An owner-authorized AES
round trip preserves image bytes and protects the new identifiers.

The command history retains submitted data and headers in the file.
Ordinary command summaries omit their values and converter parameters.
`CaptureParameters` retrieves a detached copy of local parameter data
or selects caller defaults when the precise converter name is absent.
Two commands may share one settings root. A non-command pointing to
that root and a second settings tree sharing a private descendant both
fail validation. Redirect tests distinguish origin time, checking time
and expiration and compare the expiry instant using an explicit clock.
The flag checks use the corrected table reference from EC3 issue 222.

## Press boundaries and printer's marks, 14.11.1 through 14.11.3

The revision API accepts per-box styles. It distinguishes an explicit
box from a fallback of the same size, keeps hidden styles available for
later use and allows individual styles to be cleared. The preview
checks use isolated pixel samples and the tests independently inspect
private entries and inherited coordinates. A printer's mark can select
an existing normal state by its original annotation index. Rollover and
down states stay inactive. A change that would invalidate an existing
trap network is refused. PDF 2.0 validation gives advice for a mark
overlapping the effective trim area and ignores mere edge contact.

`test_prepress_guides.py` covers the revision operations and advisory.
The two guide tables printed on the following page of the older
edition retain their existing locator numbers in the printer's mark
section. Their evidence concerns box styles.

## Separation groups and output conditions, 14.11.4 and 14.11.5

The grouped-plate controls check page membership and order, single-ink
painting, nonlinear tint transforms, process images and spot colours.
`test_press_condition.py` adds output condition registration decisions,
caller-supplied ICC data and local schema validation. Every profile
location in a PDF 2.0 reference must be a URL specification with an
escaped ASCII F, per EC3 issue 482. An embedded copy may accompany it.
No remote profile or registry is fetched.

The tests compare local profile descriptions, binary signatures, versions,
checksums and ordered colourant tables. For description encodings see
[ICC.1 v2, Table 68](https://archive.color.org/files/ICC_Minor_Revision_for_Web.pdf#page=68)
and [ICC.1 v4, Table 51](https://www.color.org/specification/ICC1v43_2010-12.pdf#page=77).
A five-component example checks metadata separately from colour
conversion. Binding a profile for rendering uses an ICC colour space
supported by the local transform engine.

A spectral ink can share a stream with other inks. `OutputSpectralData`
matches each UTF-8 colourant to one spot definition, resolves named and
default reflectance spectra, and returns the tints, backgrounds, wavelength
steps and original sample values. The reported level describes the supplied
measurements for a solid, a substrate tint series or paired substrate and
black series. `CheckOutputSpectra` additionally checks the full XML against
local schemas. `PdfCheck press-condition file.pdf 1 0 --spectra --schema
core.xsd --schema spot.xsd` exercises both paths. Neither path follows
external references in the PDF or XML.

The [ISO 17972-4:2018 description](https://www.iso.org/standard/71110.html)
and its [companion files](https://standards.iso.org/iso/17972/-4/ed-2/en/)
provide independent examples and schemas. In a separate local check, each
official example was embedded unchanged into a new PDF. With both schemas,
the two documents yielded 22 and 6 patches of 36 samples each, with zero
failures. Four original synthetic documents also passed the two schemas.
`test_output_spectra.py` covers the two reference patterns, missing
objects, ambiguous names, tint and wavelength errors, sample limits,
namespace lookalikes, XML entities and separate local schemas.
The official material is not redistributed. The software cannot establish
the physical printing conditions, calibration or accuracy of the supplied
measurements from XML alone.

## 14.11.6 Trap networks

The caller supplies page jobs with independent named states, optional zones and human-readable style text. `WriteTrappedCopy` checks the existing network and replaces the complete set from the supplied jobs. It samples edges at the requested resolution before transfer and screening, merges adjacent changed pixels into vector rectangles and maps them back through page rotation, crop, scale and user units. Individual overprinted Separation inks leave the other plates intact. Existing spot definitions are reused, with caller RGB alternates for missing definitions. External ticket parameters stay outside the PDF.

One final TrapNet annotation selects a normal form. Resource verification and version writing share the same iterative dependency traversal, including nested forms and OPI dictionaries. Legacy annotation states follow page order. PDF 2.0 composite updates use matching modification dates, whose reliability depends on subsequent editors. The PDF 2.0 trapping features are deprecated. `WritePreseparatedPage` exports a new raster-based monochrome page for each ink after trapping the composite and rebuilds each page's Version list from its new image and content stream. Empty job lists retain valid stored alternatives or produce untrapped separations when none exist. Pre-separated pages cannot be trapped again.

The new fixtures compare stored marks with live job output pixel by pixel, including spot inks, rotations and multiple resolutions. They exercise stale replacements, annotation order, substituted fonts, source permissions, both output editions and independent reopening. DeviceCMYK previews without a profile carry the existing colour conversion warning. The generated job interface receives interpreted parameters from its caller. It does not import JDF documents or operate an external job server.

## 14.11.7 OPI

`OpiProxy` resolves image and form attributes by object number, keeping file specifications, operator text, byte identifiers, TIFF tags and all version-specific geometry and colour information separate. It applies the 1.3 defaults. Version 2.0 requires a form. Stencil OPI entries are ignored. `WriteOpiCopy` replaces or clears one page resource through an incremental copy, retaining the encoded proxy data, other uses of the same stream and inherited resources. It emits keys in OPI comment order, checks both versions against the same validation rules and rejects edits that would detach a structure binding or invalidate a saved trap network.

`PrepareOpiImage` accepts top-down replacement samples directly from the caller. It applies fractional crops, gray maps, transparent white, process and spot tints, registration or full-colour selection. It returns an 8-bit proof with opacity, colourants, placement and overprint information. The host supplies the original pixels and handles final placement, colour management and overprint. No external path is opened and no OPI server is contacted. PDF 2.0 deprecates the OPI entry. EC3 issue 358 permits integer tint tokens as well as fractional values.

Focused tests cover single and array TIFF values, skewed placement, high-resolution source crops, packed two-bit samples, 16-bit registration, shared XObjects, owner restrictions and both PDF editions.

## 14.12 Document parts

`WriteDocumentPartsCopy` creates an indirect PDF 2.0 hierarchy from a flat, depth-first node list. Parent indices and sibling groups are zero-based, page numbers one-based. The writer checks ancestry, group continuity and the complete ordered page partition, then emits both range and page-to-leaf references. A record level selects all matching components. A local metadata update keeps existing node identities, navigation destinations and file associations intact. The method declines wholesale replacement of existing hierarchies.

Part traversal uses an explicit stack and accepts hierarchies deeper than the bounded recursion used for individual metadata values. The name list follows actual depth. DPM remains local, typed and independent of XMP. Exact number tokens preserve large integers, integral reals and decimal distinctions beyond double precision. New fixtures exercise 1,025 levels, 65 nested DPM containers, non-ASCII names, repeated production order, empty components, signed and encrypted inputs and invalid groups. The evidence includes EC3 issues 86, 290, 609, 610 and 612.

## 14.13 Associated files

`WriteAssociatedFilesCopy` adds PDF 2.0 links without changing the existing EmbeddedFiles name tree. It can reuse a file specification, write a direct or indirect external specification, or embed caller-supplied bytes once for several owners. Embedded specifications are indirect as required by 7.11.3. The writer records the original modification time in Params, validates the MIME token and uses `application/octet-stream` for unknown content. Collection sessions remain available for name-tree registration.

Explicit targets cover the catalog, pages, structure elements, document parts, annotations, image and form XObjects, metadata streams and marked graphics. For a table spanning pages the logical element can own the file once. A named AF sequence receives a local property copy with MCAF. A page-wide sequence encloses existing marks in outer BDC and EMC streams and keeps the original page streams intact. Point markers and unrelated tag names cannot become file bindings. EC3 issues 14, 374 and 568 distinguish the property dictionary, array and individual file relationships. The MathML supplement uses the media subtype corrected by issue 637.

The checks reopen direct and shared specifications, named and generated sequences, detached association arrays, split and shared XMP packets, protected histories and encrypted image streams. The host chooses local bytes or passive references. The writer performs no external retrieval.

## Legacy illustration verification

In 14.6.3, a clipping path terminated by n or text painted with rendering mode 7 only belongs to a completed sequence without visible objects. The 14.8.4.5 Clip check therefore runs at EMC. A visible image enclosed with its own W n crop no longer receives the finding for an untagged clipping sequence. Separate clipping-only subsequences still require the Clip tag, and a single operator that paints while altering the clipping path cannot serve as a clipping-only sequence. Controls include mapped roles, a visible image in a saved graphics state, class-based layout bounds, invisible content, PDF 2.0 scope and tables split across pages.

## Press-sheet placement, 14.11.2.1 and 14.11.3

For an intermediate page, set `PdfPrintPlacement.Press` to a
`PdfPressPlacement`. With its defaults, the physical offsets locate the
upper left of the rotated trim box and the bleed box limits imaging. The
bleed can extend past the trim on every side. The sheet cell remains a
hard limit. A placement without `Press` keeps the viewer's print area and
print clip, including on another placement in the same job.

The `print-copy --sheets` command accepts `"Press": {}` for the default
production placement. An advertisement can instead set `Anchor`,
`ClipLeft` and `ClipBottom` to `"ArtBox"` inside that object. The top
and right edges then retain the bleed boundary. The edge names refer to
the unrotated page, before page scaling, rotation and sheet offsets.

`test_press_placement.py` opens the output in strict pypdf and checks
MuPDF's rendered pixels against independently calculated paper coordinates.
The cases cover all quarter turns, inherited crop, reversed and out-of-media
coordinates, a clipped printer's mark, mixed advertisement edges and
non-overlapping cells. Enforced scaling and restricted or prohibited print
access continue to apply. The test job produces PDF output only.

## Explicit repair of legacy grouping content, 14.7.4 and 14.8

A tagged PDF 1.4–1.7 `NonStruct` group can contain real content under a
proper child. An author can use `PdfStructureEdit.WrapMarks` to select
an existing page and MCID, and supply `Span` for text or `Figure` with
its bounds and optional alternate text. The new child occupies the exact
position of the old item in the logical sequence. Integer content IDs,
indirect marked-content dictionaries and their private entries survive.
The corresponding reverse page index now points to the new child.

`ArtifactMarks` is an explicit decision to classify a selected item as
incidental. For a direct integer item in one unshared page stream, the
writer replaces the tag and inline MCID dictionary before BDC. It leaves
the paint instructions intact, removes the item from the logical sequence
and clears its slot without renumbering siblings. It refuses named
properties, extra property keys, trapping dependencies, explicit stream
references, nested MCIDs and conflicting selections. PDF 1.7 introduced
the Background type and Subtype. The first edition requires a bounding
box for Background. The second edition permits its omission.

`test_structure_wrappers.py` and `test_structure_artifact_edit.py` check
the parent tree and reading order with pypdf and the original decoded
streams and rendered pixels with MuPDF. They also cover missing and
duplicate IDs, mixed siblings, role mapping, protected revisions, encrypted
output and empty edits. No changes are made during inspection.

Four temporary copies of browser-generated PDFs provided independent
controls. Each included an incidental white rectangle. Two copies used
Background with a checked PDF 1.7 version update. The two containing
text retained PDF 1.4 with Layout and explicitly selected Span children.
Every copy preserved MuPDF pixels and extracted text. The selected
grouping violations cleared in all four copies. The two PDF 1.4 copies
retained unrelated font and version findings, which also prevented a
checked version update. The source files were unchanged.

## Explicit layout bounds and visible geometry in 14.8.5.4.3

`PdfStructureEdit.LayoutBounds` stores a nonempty rectangle supplied by
the author in default user space. Descendants must have a consistent
page and reverse index. The edit retains class defaults, other attribute
owners, shared dictionaries and their revision numbers. It refuses
ambiguous ownership, conflicting moves and protected histories. A
single-page Figure or Table with actual content needs a box in PDF 1.7.
The corresponding PDF 2.0 guidance is advisory.

`PdfStructureCoverage.Propose` is a read operation. In `structure-layout`,
set `MeasureBoundsDpi` and supply the selected element numbers in
`Objects`. The reader isolates their page marks in program order,
compares clipped vector and raster edges within one sample, rounds
outwards and inverts the crop, rotation and UserUnit. An author must
explicitly choose which rectangle to save. The reader withholds its
proposal for split pages, form or object associations, duplicate or
unresolved marks, optional content, empty coverage or inconsistent
geometry. Complex paint can require author review.

`test_structure_bounds.py` covers both editions, all four rotations,
clipping, a nested table, partial samples, shared attributes, ambiguous
associations, permissions and independent inspection of the saved
rectangle and unchanged rendering. It also checks the normal appearance
and Hidden conditions for legacy linked annotations under 14.8.2.2.1.

Seven small external PDFs yielded four measurable Figures and three
groups containing only links without a normal appearance. The latter no
longer trigger a missing-box finding. The four results covered 2, 15, 2
and 2 marked sequences. Independently isolating these programs with
pypdf and measuring MuPDF alpha at 144 dpi agreed on all 16 edges
within 0.001 user unit. On temporary copies the supplied boxes removed
all four targeted findings and preserved decoded page instructions,
text and pixels. Unrelated version, font and grouping findings remain.
All source bytes were unchanged.

## Independent printer's marks in 14.11.3

Add `PrinterMarks` to a `PdfPageEdit` in a PDF 1.4 or newer revision.
Provide one rectangle per mark in default user space. Choose
`RegistrationTarget`, `Cut`, `GrayRamp` or `ColorBar` in each appearance.
The optional `Name` identifies the mark. An appearance may provide
human-readable `Style` text. Name each alternative with `State` and select
one on the mark when there is more than one normal form.

The writer leaves page drawing instructions unchanged. Every mark is
an independent indirect annotation with Print and ReadOnly flags.
Targets and cuts address all plates. Process bars reuse four named
Separation definitions and a ramp uses Black. A pre-separated page
can accept a mark that addresses every plate or a black ramp on the
black separation. A bar needs a composite page. A CMYK preview without
a suitable destination profile retains the corresponding reader
limitation. Printer's marks over the effective trim remain advisory
in PDF 2.0.

`test_printer_mark_creation.py` checks the annotation dictionaries with
pypdf and the placement of a target and ramp with MuPDF. It verifies
individual samples on the four process plates and one spot plate,
stored alternatives, older version guards, encryption, permissions,
signed histories and trap dependencies. These are digital controls.
Press calibration and mechanical registration need device measurements.

One revision can add or remove a text note alongside new marks. The
test preserves the correct order through a private indirect annotation
array update. The existing poster writer requires a separate save
from page edits. A direct library check confirmed the combined request
writes zero bytes. In either successive order, both the poster and
printer's mark keep their normal forms.

## Combined entries for 14.6 and 14.7

`PdfDocument.MarkInformation` records the presence of the dictionary
and the three declared booleans. A missing declaration remains null.
The effective value defaults to false. Inspection distinguishes an
absent dictionary, an empty dictionary and an explicit false value.
Validation handles malformed declarations and the PDF 1.6 version
boundary independently. PDF 2.0 deprecates Suspects. An author's
Marked flag alone cannot establish that the document conforms.

`test_structure_key_sets.py` combines all five marked-content operators
with local and named properties. A second fixture connects the tree
root to its ID and parent indexes, a page mark and a whole form. The
tests independently check the source dictionaries with pypdf and follow
the forward and reverse relationships through the reader. Both editions
exercise nested logical items, unlinked tags, classes, revisions and
ordered user properties with optional display and visibility entries.
The PDF 2.0 fixture adds namespace ownership, a schema, pronunciation
entries, cross-references and associated file links at two levels.
The overall logical structure obligation continues to depend on
several separate mechanisms.

## Warichu and contextual lists in 14.8.4

`PdfStructureStyle.Warichu` measures a standalone WP, WT, WP assembly.
The caller supplies shaped runs and keeps inseparable text together.
The reader balances two WT lines or accepts an explicit permitted
`WarichuBreakAfter` split. The punctuation shares the outer baseline.
The result preserves every run and reports overset. The caller retains
responsibility for language-specific break selection and wrapping
across surrounding lines. The tests cover all eight PDF 2.0 writing
directions, nested NonStruct wrappers, reordered components and the
different containment rules for WP and WT.

In the PDF 2.0 standard namespace, a list inside a block defaults to
inline. A list outside a block defaults to block. The legacy namespace
retains its block default. `test_structure_list_context.py` checks
role mapping, explicit placement and the resulting spacing rules.

## Combined checks for 14.7, 14.8 and the production tables

The chapter review links 81 table headings, 11 text locations and two
correction entries to specific reader, writer or diagnostic examples.
Each heading records the observed keys or behaviours. A table heading
does not extend those observations to every possible combination.

In both editions, a writer revision binds a second page sequence to
a mapped paragraph, adds a user property and retains the original
page instructions. An independent pypdf read checks declaration flags,
the order of the forward links and both reverse slots. The paragraph
uses explicit Unicode word separation and a pagination footer. The
logical and assistive readings omit the footer. The layout reader
recovers block placement and both indents. Declaration tests also
exercise untagged files and invalid claims. This is a producer example.
The semantic accuracy of other publishers' tags still requires review.

A vertical tree exercises the corrected layout groups in EC3 issues
223 and 226. It tracks sources for inherited values and checks that
columns, padding and dimensions remain local. A separate mixed line
test fixes a missed boundary in 14.8.5.4.5. With LineHeight set to
Auto the text run keeps its original height. Both line placement and
reflow now include the shifted top and bottom edges when aligning an
inline figure. Raising or lowering the run changes the combined bounds.

## Annex L attachment checks

The two EC3 attachments agree across 1,764 cells. The workbook agrees
with the printed containment rules for 712 listed entries. The local
comparison in `annex_matrix_compare.py` found no differences across
1,722 direct combinations, 31 inline contexts and 24 repeated edges.
`test_structure_aggregate.py` adds all 42 root positions, including a
direct content item. Numbered headings use one representative for the
matrix row. Separate cases check multiple roots, role-mapped elements
and the Figure restriction on WT. The comparison reads the
attachments in memory from a locally supplied copy of EC3.
