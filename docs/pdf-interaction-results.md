# PDF interaction checks

## Destination geometry

The ISO 32000-1 and ISO 32000-2 reader resolves legacy name keys, byte-string keys in name trees, local explicit destinations, outlines and page actions. In PDF 2.0 a valid structure target takes precedence over the page destination. The first marked-content or object reference is found depth first in child order. A valid but empty target uses the first page. The viewer applies a passive local opening destination without executing a chain of actions.

`PdfDocument.ViewTarget` normalises the target page's crop, rotation and user unit in displayed points. `PdfViewTarget.Resolve` converts viewport dimensions in device-independent pixels into a scale and a page-local origin. XYZ keeps omitted coordinates and null or zero zoom. FitH and FitV exchange axes after a quarter turn, as do FitBH and FitBV. Fit and FitR preserve aspect ratio and centre the specified area. The native page view and the HTML page script add enough scrollable area for explicit positions near a boundary. The last user-selected preset remains available when a different document opens.

For FitB, FitBH and FitBV the Skia traversal uses transformed tight path bounds, stroked outlines and clipping, excludes paper and link hitboxes and falls back to the crop on a blank page. Expensive clipping operations use conservative rectangular bounds when curve budgets are exceeded. Repeated fills can use the enclosing clip. The viewer limits scale to 5–6,400 percent. A page anchor remains available in standalone HTML when the viewer script is absent.

The paired destination fixtures in `tools/PdfCheck/test_destination_views.py` exercise all four page rotations, nonzero crop offsets, a user unit of two, structure order, optional parameters, a curved boundary and clipping. The focused run passed 59 tests. The full suite passed 1,149 tests. The outcome of each of the 6,512 corpus files stayed unchanged.

`tools/PdfViewerCheck` and `tools/PdfCheck/viewer_web_check.py` use the same second page with a rotated crop, an off-centre content rectangle and a destination near the lower right corner. In a 1,220 by 680 window the tests measure the page relative to the visible viewport, allowing 1.1 device-independent pixels for layout and scroll rounding and 0.0001 for scale. They include actual link handling, view restoration with null parameters, all eight modes and two-page layouts. The native harness also opens the outline panel. All 30 cases passed separately in the Avalonia headless viewer, Chrome and Edge. The browser probes use the generated HTML and the production page script with a disposable local browser profile.

## Navigation and action validation

ISO 32000-1 and ISO 32000-2 file checks cover viewer preferences, printed page ranges, label keys, explicit and named destinations, outline linkage, page beads in article order, transitions, sub-page navigation and local and remote action parameters. For PDF 2.0 the checks include structure identities, document parts, consistency of part and page references, rich media commands and the corrections for bead order, internal view names and part metadata. A dictionary reused by different trigger owners is checked once per relevant owner. Backwards and forwards edges are examined from the primary presentation node. The checks deliberately leave external files, URLs, platform commands, scripts and submission targets untouched.

The focused run passed 69 tests including the 16 paired cases in `test_part_actions.py`. The full suite passed 1,165 tests with no skips. All 6,512 corpus outcomes remained unchanged. For the independent comparison, `tools/PdfCheck/navigation_compare.py` compares the ordered list of local link destinations per page and the level and destination of each outline entry to PyMuPDF 1.28.2. Both direct and named local links count. All 65,113 local links and 12,675 outline entries agreed across the 39 readable inputs from the local references and viewer fixtures. One protected file was excluded. This comparison checks resolved navigation and cannot establish general conformance of malformed actions.

## Annotation appearance and input

For ISO 32000-1 and ISO 32000-2 sections 12.5 to 12.7 the reader honours the stored normal, rollover and down appearances. A stored stream is treated as a group. Regeneration supports markup, dimension lines, cloudy shapes, standard note, attachment, sound and stamp icons, button captions and icon fitting and open popup text. The exact look of reader-generated icons and clouds is a design choice. A fixed print watermark is mapped to the logical medium, one page per sheet. Tests use the page medium including rotations, nonzero crop origins and a non-default user unit. Hardware-specific imposition, printable margins and physical printer output were not measured.

The rich label layout follows ISO 32000-1 section 12.7.3.4 and the [XFA 3.3 rich text grammar](https://pdfa.org/norm-refs/XFA-3_3.pdf#page=1187) referenced from ISO 32000-2 section 12.7.4.3. It lays out local fonts, text runs, lists, decorations, tabs, leading, margins, superscripts and subscripts in bounded boxes. Remote style sheets, script and unrecognised elements are ignored. It uses available glyph metrics, so fonts absent from the source can change line breaks. A generated note or stamp is illustrative. A redaction appearance leaves the underlying content intact.

`AnnotationAreas` and `AnnotationAt` expose displayed geometry without exposing payloads. Both viewers send hover, press, matched release, cancellation, focus and activation through `DispatchAnnotationInput`. The point for a mapped URI is transformed back into the annotation's space and supplied only on a primary click. The application decides what to do with an external URI. Standard tab orders use displayed page orientation. Untagged items follow the tagged ones in structure order. Equal positions retain their source order. The initial visible target is the last eligible annotation covering the point. Transient input state is independent of print and export. The browser bridge checks a per-session identifier, discards stale updates and repaints individual page contents. Protected scenes are kept in the native viewer.

The 78 focused rich-text, form and annotation tests and the subsequent 63-case interaction run passed. The full suite passed 1,192 cases at the first input milestone. A further drag test and a four-rotation image-map test cover the event restrictions in 12.6.3 and the different encodings in Tables 206 and 210. The 6,512-file comparison retained all previous outcomes. `tools/PdfCheck/appearance_compare.py` rendered 32 two-edition fixtures with four AP matrices, all quarter turns and distinct colour patches at 144 dpi. Against MuPDF the 1,324,346 solid pixels had zero maximum channel difference. Against Poppler the 1,329,314 selected pixels also agreed exactly. Selection omits a one-pixel band around each reference colour boundary to isolate antialiasing.

The Avalonia headless test passed 42 checks including real pointer and keyboard events on the native control, active field selection, a checkbox, notes, drag cancellation, a nonrectangular hit and a change of destination zoom. Chrome and Edge each passed 39 checks of the page script, including the message sequence, content replacement with a pressed scene, keyboard input and rejection of an old session. The browser test uses a recording message sink. It does not simulate operating system URL launch or run an embedded WebView control.

## Actions and presentations

For clauses 12.4.4 and 12.6 of both editions, a view tracks the open page and the set of geometrically visible pages separately. The test visits a two-page spread, changes only the active page and then removes one visible page. Hidden annotations still receive their page events. A page may request a local jump. The viewer limits repeated jumps to eight per burst. The action API blocks malformed cycles and reentrant callbacks. The original source remains unchanged.

The optional host can approve each request by action type, event, page and object identity before receiving any program or destination data. Document initialisers run through this boundary once on entering an opted-in view, in name-tree order. The test host records metadata and lengths. It makes no network requests and starts no programs. An unsuccessful handler blocks the action's descendants. Effects outside FreeSlate are the host's responsibility and cannot be undone by restoring the local action state. Field data exchange and playback are tracked separately in the forms and media groups.

The full-screen player supports node steps, page and node timers, forward and reverse actions, manual navigation and restoring the original layer state. Tests exercise Split, Blinds, Box, Wipe, Dissolve, Glitter, Fly, Push, Cover, Uncover, Fade and replacement. They use 120 by 90 pixel plates, six progress values for each style, moving boundaries in multiple directions, opacity, endpoints and partially transparent surfaces. Tests check the geometry of the changed pixels and the selected state. Random ordering is deterministic for reproducible playback. Screen timing depends on the viewer's drawing rate. The native window targets 20 ms frames with at most four million pixels per slide.

The 59 focus checks and 1,205 regression tests passed. A further 12-case run includes script initialisers and rejects repeated or misordered tree nodes. Validation of the same 6,512 files had unchanged outcomes. The native viewer passed 50 checks, including the primary step, both arrow directions, exiting full screen, and independent catalog and page events on two trips through the first page. Chrome and Edge each passed 41 checks including page notifications. These are behavioural checks against explicit event traces and expected geometry. No external program or protected-media player was used as an action oracle.

## Outline hierarchy

The [six-entry example](../tools/PdfCheck/test_annex_examples.py) exercises H.6 for both editions, fully and partially expanded. The public bookmark list stays in preorder, including hidden descendants and headings without a destination. Each entry has a zero-based parent index when applicable, child and opening flags, initial visibility, bold and italic flags and an optional RGB colour. A closed parent hides its descendants without changing their individual opening states. An empty outline root omits Count under 12.3.3, even though H.2 in the 2008 edition shows a zero.

The [headless viewer check](../tools/PdfViewerCheck/Outline.cs) opens **Lesezeichen**, collapses a branch and restores it using a second control. It then uses arrow keys to reach and leave the initially hidden child. It checks display styles, successful navigation to page two and the original file bytes.

The same application examples exercise an empty page with metadata, a change between two fonts with a separately drawn underline (EC3 #563), dashed and solid strokes compared with MuPDF, and a 62-page tree split into subtrees of 36 and 26 pages. The font example allows a reported substitute for non-embedded Helvetica. The tests use freshly constructed documents with their own dimensions, text, objects and offsets.

## Catalog opening panels

[Catalog fixtures](../tools/PdfCheck/test_catalog_view.py) pair each of six PageMode names with one PageLayout in each edition. The checks include malformed names, defaults, and the change to indirect destinations, outlines and threads in PDF 2.0 EC3 issue 106. [Avalonia checks](../tools/PdfViewerCheck/CatalogPanels.cs) open real PDF inputs and operate the controls in a headless window. They cover bookmark navigation, visible previews with page labels, the document title, reload after changing and closing a panel, layer visibility, attachment selection and opt-in presentation. A page at preferred magnification 1.375 is followed by a document with no such hint. The check confirms the option is cleared.

The Viewer shows generated previews in the current layer state. The independent stored thumbnail API still returns a file's supplied image. No external attachment is launched. The save button requires an interactive destination and never proposes a PDF-supplied host path. The file picker and a physical display were outside this headless run.

## Window and print preferences

The [frame API](../src/FreeSlate/Pdf/PresentationFrames.cs) uses the area setting for the size of the page and the clip setting for its visible paint. Use `PdfDocument.ReadPreferredPage(number, printing)` for a single rendering. The ordinary `ReadPage` overload continues to use the crop box. The viewer carries the screen frame through navigation, clipping and annotation hit testing. Optional boxes default independently to the original crop box. A viewer can reveal controls with Escape or F8. A password prompt also restores them. There is no separate menu bar. A request to fit or centre the document applies to a normal window within its monitor's working area. A full-screen presentation still requires a user action.

The viewer's **Drucken** dialog takes its initial values from `PdfDocument.PrintPreset`. It accepts one-based ranges, copies, paper size tray selection and duplex settings. PDF 2.0 can lock the print scaling to original size. The dialog and the overload `WritePrintCopy(stream, settings)` both honour this lock. The generated document contains all pages with the chosen presets in its new catalog. Print area and clip are already reflected in those pages. No viewer hiding flags, actions or scripts are needed to carry the presets. The application opens this file in the user's PDF program only after confirmation. A receiving print program can ignore presets. No jobs were dispatched to a physical printer.

[Output checks](../tools/PdfCheck/test_presentation_frames.py) cover independent page and clip sizes, the four quarter turns, user units, missing boxes, an empty intersection, malformed controls, rejected overrides, copy count and inclusive ranges. Strict pypdf inspects the catalog and MuPDF renders the pages. The [headless viewer checks](../tools/PdfViewerCheck/ViewerPreferences.cs) exercise controls, cancellation and keyboard recovery.

```powershell
dotnet $check preferred-page file.pdf screen.png 1
dotnet $check preferred-page file.pdf paper.png 1 --print
dotnet $check print-copy file.pdf print.pdf
'{"PrintScaling":"None","PrintPageRange":[{"First":1,"Last":2}],"NumCopies":2}' | dotnet $check print-copy file.pdf custom.pdf --settings
```

## Deep outlines and page labels

The reader, structural audit and navigation writer use the same iterative [outline walk](../src/FreeSlate/Pdf/OutlineWalk.cs). It checks sibling endpoints, parents and cycles and counts initially visible descendants from the leaves upwards. Closing an ancestor hides its subtree without changing the saved state of another heading. The structural root is separate from the first bookmark. Boundaries include 250,000 entries and a title budget.

The [outline tests](../tools/PdfCheck/test_outline_order.py) generate a 2,049-level document in each edition. The tests read the labels and destination, validate the original and the copy, then use an independent iterative [pypdf audit](../tools/PdfCheck/navigation_audit.py) to compare references, counts and the destination. Other examples combine opened descendants with closed parents and distinguish a missing endpoint from an indirect null.

[Page label tests](../tools/PdfCheck/test_numbered_labels.py) cover 208 pages across the first four uppercase and lowercase blocks. The alphabetic scheme repeats a single letter as described in the [published corrections for 12.4.2](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html) under issue 593. For example, page numbers 27, 28 and 52 give AA, BB and ZZ. The zero-based page index stays independent of this text.

`ReadPageLabel` exposes the exact range number and length. `Slice` reads up to 1,048,576 UTF-16 code units at an arbitrary nonnegative offset. The ordinary display shortens the middle of labels over 16,384 units and reports `LabelTruncated`. Tests check distant slices of alphabetic and Roman labels, label boundaries and exact integer starts after reordering. The output check inspects the number tree with pypdf and the integer tokens in the file.

## Articles and presentation timing

[Article fixtures](../tools/PdfCheck/test_thread_information.py) check standard and private information fields. PDF 2.0 metadata stays associated with the thread even when Type is omitted. The digest check uses the original XML bytes. The custom information dictionary is distinct from the metadata owner.

[Presentation tests](../tools/PdfCheck/test_navigation_timers.py) cover entry into the terminal step in both directions. The opposite link remains available. A blocked request preserves pending timers. A page timeout at the document edge leaves a pending step timer active. Local actions that change page take precedence over a redundant link in the same direction. This follows the entry and reversal cases in [issue 304](https://github.com/pdf-association/pdf-issues/issues/304).

## Annotation borders and states

The [common-entry tests](../tools/PdfCheck/test_annotation_contracts.py) include indirect null values, free text in M and PDF dates. `AnnotationModifications` returns the page's zero-based positions and the original decoded modification strings. The viewer shows them with one-based positions and clears the previous page when the selection changes. The display query checks extraction rights and bounds the result to 100,000 rows and a 4 MiB input budget including subtype data. An item's group can supply the effective M value.

The PDF 2.0 appearance exception compares both pairs of coordinates as decimal numbers. This distinguishes a point from a rectangle with unequal coordinates rounded to the same floating-point value. A link without an appearance and with Print set exercises the version difference in Table 167.

[Frame tests](../tools/PdfCheck/test_annotation_frames.py) compare all pixels outside Rect on a 120 by 90 image. The test set includes thick square and elliptical borders, an underline thicker than the box and cloudy contours with one-unit insets. Opposing strokes stop growing once they fill the interior. Cloudy contours are clipped to the original rectangle. Dash tests compare the default, explicit patterns, a dangling optional value that resolves to null, an unknown style and the overriding BS entry.

Stored-state tests use solid red, green and blue forms to distinguish an empty name from an absent AS selection. Unfamiliar types use N under all three pointer conditions. The AP name directory requires form streams with valid dimensions and matrix. A string naming an entry is insufficient in the annotation itself.

## Input and local media

The [callout tests](../tools/PdfCheck/test_callout_appearance.py) distinguish a FreeTextCallout leader from unused coordinates on an ordinary label. They cover separate inset distances, a caption on a line of width zero, clockwise slashes, filled reverse arrowheads and the version introducing a link border style. The [PDF Association clarification on link borders](https://github.com/pdf-association/pdf-issues/issues/299) resolves the printed discrepancy. The file check accepts the corrected PDF 1.3 threshold.

The [attachment checks](../tools/PdfCheck/test_attachment_input.py) use two icons with different descriptions for the same file. Press and release must match. Keyboard activation also identifies the file. The sidebar selects only the associated streams and displays the activated annotation's text. Returning to the file list clears that choice. Saving remains explicit and never uses an embedded path. The popup tests also distinguish an indirect null from a parent that overrides text and date.

The [local playback tests](../tools/PdfCheck/test_play_input.py) cover sound without a popup and five movie activations with the same title. A false A disables playback. A true, absent or null A requests defaults. An activation dictionary supplies the playback options. A cancelled drag, a hidden sound and a read-only movie cannot request playback. Neither moving the pointer nor opening the document starts the player. On the desktop the user confirms the selected local item before decoding. The host can still decline a format or require a second gesture to start playback. The headless tests exercise selection and cancellation without starting the audio device.

## Action order and local cancellation

The action walker keeps a cursor for each active successor array. A repeated action in two sibling positions runs twice. A cycle on the active path stops execution. A rejected request skips the rejected branch. Cancellation before the next operation or after the last callback restores the document's local layer, form and annotation changes. An action the host has already taken lies outside that rollback. Hosts can choose the overloads of `DispatchAction` and `DispatchDocumentAction` with a cancellation token.

The two editions were checked with 2,049 linked operations. Every parent, depth and subtype in the inspection output was compared with the independent pypdf object graph. The last jump preserved the requested position. Other controls cover null optional entries, a field validation chain with 257 operations and late rejection, and the five separate catalog lifetime notices. The recording host accepts or declines requests without evaluating scripts. Register an explicit host to receive external requests, including document save and print events.

## Remote destinations and external requests

The reader exposes the two steps of remote navigation separately. `IPdfActionHost.Allow` grants access to the selected action data. The host chooses and opens the destination file independently of the untrusted file specification. `ResolveRemoteDestination` on that document resolves a page, a named destination or a thread and bead. A valid PDF 2.0 remote structure ID carries an independent view. If it is unavailable or malformed, the ordinary page or name remains the fallback. The receiver uses zero-based array positions on input and one-based page numbers in results.

An embedded path may ask the host to move to a containing document. For a child, `ResolveEmbeddedTarget` returns the attachment indices of the indicated name-tree entry or file attachment annotation. A separate authorised read obtains its bytes. In both tests, the byte strings `41` and `FEFF0041` display as the same letter. They still select different pages and different files. The selector for a named page is a byte string under [issue 258](https://pdf-issues.pdfa.org/32000-2-2020/clause12.html). A distinct legacy PDF name cannot substitute for it.

For launch data, the host identifies the target kind. `SelectLaunchTarget` chooses legacy Windows parameters when available, prefers the general file specification in PDF 2.0 and keeps platform byte strings separate from display values. It suppresses application parameters for a document selection and uses the window preference only for a PDF. No test starts a program or spool job. The [paired controls](../tools/PdfCheck/test_remote_targets.py) also cover 257 target steps, a broken relationship selector and article navigation in a second caller-supplied document. The bead selector follows the dictionary or integer types in Table 209. The repeated sentence about title lookup at the end of the B description is applied to thread selection.

## Intermediate frames and media policy

`PdfDocument.ActionTransition` is a synchronous paint opportunity before the next action. Changes made to that point are visible to a renderer, including temporary layer selections. The observer may capture a frame or perform the transition before returning. It cannot dispatch a second action during this callback. The presentation window queues intermediate slides followed by the final state. A manual step can skip the remaining animation. The queue allows up to 128 transition captures and 32 million captured pixels per sequence. The last action's transition remains available in the presentation frame for existing callers.

The [effect tests](../tools/PdfCheck/test_action_effects.py) alternate a blue optional layer over red, observe a red pixel on the wipe and a blue one on the dissolve, then confirm that the layer is off at the end. The window test advances a two-effect step and skips to the next page. Other controls distinguish URI map coordinates on a release and its successors from hover or document events. A present Repeat flag overrides synchronous sound, including an explicit false. A rendition with a screen reference requires membership on the specified page. A hidden screen can still qualify. The script option needs a separate host grant. The RichMediaExecute boundary checks the selected instance and restricts forwarded arguments to text strings, numbers and booleans. The tests use an inert recorder.

### Document links, script strings and idle media controls

The recorder compares the resolved target of a relative link with the expected absolute address. A host-supplied web origin can serve as the base when the catalog provides none. Local filesystem addresses do not qualify. Legacy PDFDocEncoding and big-endian Unicode are checked in both a byte string and a stream, with explicit authorisation and denial. No script is evaluated during these tests. Idle pause and resume leave playback unchanged. A failed attempt to start a rendition without an available player returns a blocked action.

## Document requirements and script dispatch

ISO 32000-1, 12.10 and ISO 32000-2, 12.11 use the same catalog key. Open and inspect the file without activating a script. `RequirementAssessment` reports each kind and whether this processor can check it. Support describes the default processor policy. In particular, a host callback does not establish support for all ECMAScript APIs. In PDF 2.0 an unmet, partially supported, disabled or unverified requirement incurs its whole penalty. The default is 100. A total of 100 still allows presentation. At 101, page presentation and interactive dispatch stop. File diagnostics, the assessment and explicit repair of the declarations remain available. No field or FDF script is offered to a host on a blocked document.

In PDF 1.7 the only standard type is `EnableJavaScripts`. This edition expressly prohibits the `RH` key. The reader reports its use. A caller can authorize a separate session for ordinary document scripts. In PDF 2.0 an `RH` dictionary or array may identify an alternative by name. When this processor can check the parent declaration it disables the named JavaScript action before offering any script, including aliases and uses of the same object by other triggers. The result of that check can be negative. Other document initializers keep their name tree order and need explicit permission. An unrecognized handler subtype has no effect. If a parent requirement cannot be assessed, any named action remains subject to ordinary host policy. The report exposes no handler names or programs. The [event tests](../tools/PdfCheck/test_requirement_handlers.py) include a disabled invalid compressed program, an alias, independent siblings, a form calculation, a declined FDF callback, both sides of the penalty boundary and all 25 PDF 2.0 types.

### Saving a declaration

Set `PdfRevisionEdit.Requirements` to an ordered array of `PdfRequirementDeclaration`. Omitting the property retains existing declarations. An empty array removes the key. `PdfCheck amend source.pdf copy.pdf changes.json` accepts this example for a PDF 2.0 document that already has a unique named JavaScript action called `guard`.

```json
{
  "Requirements": [
    { "Kind": "OCInteract", "Version": "2.0", "Handlers": [
      { "Kind": "JS", "ScriptName": "guard" }
    ] },
    { "Kind": "Markup", "Penalty": 0, "Handlers": [
      { "Kind": "NoOp" }
    ] }
  ]
}
```

This operation needs permission to modify the unsigned document. It cannot create or execute a program. Use a two-part version name for PDF or a three-part one for U3D or PRC. For a vendor-specific PDF extension, supply `Extension` instead of `Version`. The external registration remains the author's responsibility. An `Encryption` declaration refers to the current protection parameters. A direct trailer dictionary stays direct and a protected copy of its parameters is reused in the body. An indirect encryption dictionary retains its original reference. An optional `SignatureProfileIndex` selects a signature profile from the original requirement list, counting from zero. It has no trust or signing effect.

Checked saves retain a reader capability limitation in the returned report, even when every structural check passes. A deliberate requirement can prevent this reader from presenting the new document. Invalid declarations still abort the checked save. [Independent revision tests](../tools/PdfCheck/test_requirement_revision.py) use strict pypdf and MuPDF, including an explicit removal, a PDF 1.7 to 2.0 upgrade, combined page changes, encryption, denied permissions and ambiguous names.
