# PDF multimedia review for ISO 32000 chapter 13

The fixtures below exercise the library's document reader, validator and explicit playback host. The host supplies display and decoder information. None of the fixtures requires a network connection or an audio device. The tested cases are examples of behaviour for the two editions. They do not establish exhaustive conformance.

## Renditions and media clips, 13.1 to 13.2.4

* `test_rendition_graph.py` checks nested selectors and sections beyond 1,000 levels, sibling fallback, cycles, action order and the named rendition directory. The lower bound for minimum bit depth is zero in PDF 1.7 and one in PDF 2.0. Screen dimensions allow zero in both editions.
* `test_clip_policies.py` checks that the clip declaration supplies the media type independently of the embedded file subtype. PDF 1.7 reports a malformed MIME declaration as advice. PDF 2.0 checks the full declaration, incorporating EC3 issue 257. The specific clip and section tables govern their respective fields despite the table reference changed by issue 179. The duplicate sentence removed by issue 414 leaves the default for an unrecognised temporary-file policy in effect.
* `PdfMediaPlan.ResolveMediaReference` combines the optional base in the media with the clip base or the host-supplied document URL. It never uses the catalog URI base or checks the destination. A player that cannot accept a mandatory base cannot play that candidate.
* An absent marker map means the decoder has no marker facility. An empty map means the decoder supports marker lookup and found none. Missing and out-of-range markers leave the previous boundary intact. Unsupported mandatory lookup advances selection to another candidate.

## Playback and presentation, 13.2.5 to 13.2.6

`test_media_frames.py` covers percentage volume, controller requests, the initial paused state, fractional offsets and frame zero. It checks all 36 anchor and reference combinations. `PdfMediaEnvironment.FloatingFrame` describes the space outside the requested media area in physical pixels. `Bounds` stores the initial outer rectangle and `PlaybackBounds` identifies the enclosed playback area. The tests include a gap in the desktop and overlapping monitors. Each floating-window field is considered separately when combining required and preferred settings, including the dimension pair. EC3 issue 662 clarifies the treatment of preferred settings.

The local desktop player preserves a visible host label and an exit control. It reserves space for host controls, adds a bounded localised title when available and constrains proportional user resizes within the available working area. Very small requested windows can be enlarged to keep controls reachable. The deterministic host tests exercise window policies and clock states. They do not measure physical monitor placement or native audio output.

## Selecting players, 13.2.7

`test_clip_policies.py` checks the combined player lists, including when a PDF form uses the processor as its implicit player. A partially recognised player restriction is withdrawn from the positive list and treated as an exclusion. The relocation of the introductory paragraph in EC3 issue 449 preserves that algorithm.

The URI scheme comparison ignores case. The product name is unescaped once as UTF-8 and compared case-sensitively. The literal characters permitted by [RFC 2396 section 3.2](https://www.rfc-editor.org/rfc/rfc2396#section-3.2) and [RFC 3986 section 3.2.2](https://www.rfc-editor.org/rfc/rfc3986#section-3.2.2) differ for the colon and at sign. The validator checks the second-class name form without certifying ownership of a registered prefix. Version comparisons use exact integer components, zero padding and an unlimited upper bound for an empty array. Operating system names remain case-sensitive byte strings.

## Sound streams, 13.3

`test_sound_playback.py` checks both an annotation and an action whose file specification carries self-describing media. Sources can be embedded or supplied explicitly through the existing stream-binding API. A missing source stays unavailable. Inline bytes never substitute for a missing external source. The tests cover the external decoding filter and require a usable audio container.

On inline sampled waveforms, validation checks the explicit rates for raw and signed data and the mono, eight-bit, 8000 Hz restriction for muLaw. The decoder remains able to recover nonstandard PCM rates. Private CO containers keep their codec-specific metadata checks. `PdfPcmAudio.ForPlayback` converts to a host rate and channel count. It averages source intervals for downsampling and uses linear interpolation when increasing the rate. Stereo output from wider sources averages alternating channels because the format has no speaker map. The tests compare the resulting signed samples directly.

## 13.4 Movies

Tests in `test_movie_presentation.py` distinguish a movie with a normal appearance, a separate poster image, a Boolean poster request and a missing poster. A true request can use an embedded MP4 cover or a timed, independently encoded JPEG or PNG sample from a local QuickTime track. The reader checks the movie clock, track edit, chunk layout, sample size, description and data reference before exposing a picture. External references, damaged offsets and unsupported codecs leave the fallback appearance in place. These cases do not establish support for arbitrary QuickTime tracks.

The movie parser uses the [QuickTime movie header](https://developer.apple.com/documentation/quicktime-file-format/movie_header_atom) and [sample tables](https://developer.apple.com/documentation/quicktime-file-format/using_sample_atoms). The [MP4 cover art convention](https://mutagen.readthedocs.io/en/latest/api/mp4.html) supplies the recognised JPEG and PNG tags. These container details are separate from PDF syntax.

Additional cases check the signed 32-bit boundary, longer big-endian timestamps, separate scales for start and duration, rotation, size, floating placement and controller state. `test_movie_events.py` drives the local playback page with a simulated host and media events. A synchronous movie retains control while playing or paused. Playback completion and closure release it. Real-time transport and audio output depend on the platform codec and playback policy.

## 13.5 Alternate presentations

`test_slide_roots.py` distinguishes canonically equivalent Unicode names with different UTF-8 bytes in separate name-tree leaves. The resolved root identifies the exact object that can be read through the local resource API. File specifications preserve the grant checks of the embedded file they name. EC3 issue 481 changes advice on storage in an informative note. A typed direct resource remains readable, with independent file-specification checks for embedded files in PDF 2.0. No slideshow script is executed.

## 13.6.1 and 13.6.2 Artwork and annotations

`test_artwork_output.py` combines page-open, page-close, partial visibility and explicit-only activation. `NotifyArtworkPages` accepts one current page and a set of visible pages. The grant remains local to each session. The active member requesting a live timeline takes precedence for a shared reference. Closing that member releases its request if another instantiated annotation remains open.

The separate `ReadArtworkOutputPage` API explicitly authorizes static 3D rendering for print. It checks extraction, presentation and printing permissions. A printable PO or PV annotation gets a private initial view at the first keyframe. Hidden annotations stay hidden and XA retains its normal appearance even while the on-screen model is active. The print scope has its own model budget. Scripts, custom decoders and the running viewer state are excluded. The ordinary print path uses normal appearances without opting in to model decoding.

The 3D-specific requirement for a normal appearance also applies to a zero rectangle. The tests include a selected normal appearance state. Direct and indirect annotations can resolve geospatial registrations by media index, including distinct world points at the same horizontal position.

The desktop player starts with the requested toolbar and navigation pane visibility. It can switch between the embedded page and a standalone model view. Windowed presentations use the owner's presentation area, reading direction and size constraints. `PdfViewerCheck` verifies page and model rendering, the two controls and point-based window placement. Embedded transparency is tested against a coloured page. The viewer keeps script execution disabled and lets the user initiate animation. Automatic, unrestricted model execution is outside the tested scope.

## 13.6.3 Streams, animation and shared instances

`test_artwork_streams.py` checks resource names in PDFDocEncoding and UTF-16BE, opaque path-like keys, embedded file specifications and objects with no stream bytes. Each read checks the model and the selected local stream. EC3 issue 362 marks this name tree as deprecated in PDF 2.0. The viewer can still read legacy entries, with a portability diagnostic for PDF 2.0 documents. Instantiation scripts remain inactive. The test for an unknown model subtype exercises a page-triggered attempt and a second explicit attempt, then compares the fallback appearance pixel.

Animation tests exercise missing, unknown, linear and oscillating styles, including zero and negative counts, time scaling and terminal frames. A direct stream is distinct from a shared 3D reference. Stream subtypes identify external 3D formats. The included U3D and PRC readers support the revisions, block types and geometry covered by the decoder fixtures. This evidence does not establish full implementation of those separate format standards.

## 13.6.4.1 and 13.6.4.2 Cameras and projections

`test_artwork_projections.py` checks the supplied and inferred centre of orbit, view path advice, numeric perspective diameters and each binding for both projection families. An object outside the projected cone circle can still lie inside the rectangular view. Explicit near and far planes are independent of the model. The automatic interval follows visible geometry, node changes, camera motion and the current frame. The interval deliberately leaves space around the geometry. Its exact margin is an implementation choice.

## 13.6.4.3 to 13.6.4.5 Background, rendering and lights

`test_artwork_rendering.py` checks view-box and full-annotation background extents, colour fallbacks, inclusive crease angles, single-colour and shaded PRC wire segments, and transparent hidden-line masking. A named Hard or Headlamp light adds an ambient contribution even to a dark material. The renderer retains the model lighting for the Artwork style and ignores it for None. Existing colour and raster fixtures exercise direct active rendering, material profiles, the standard mode set and the preset lighting choices. EC3 issues 38 and 39 govern background colour values and the independence of active artwork from appearance-stream settings.

## 13.6.4.6 and 13.6.4.7 Cross sections and node state

`test_artwork_sections.py` checks sections that pass through animated models and the independent shading of the removed side. Bounds include translations, keyframes, mesh range endpoints and sampled rotation arcs. Sampling cannot certify the extrema of arbitrary deformation between frames.

`test_artwork_instances.py` checks Unicode node identifiers, visibility and opacity changes, and isolation between RichMedia instances. Under EC3 issue 156 a STEP model uses one of four registered media types. It belongs to a RichMedia instance and its node identifier follows AP 242. The built-in reader retains the normal appearance without a STEP decoder. A host may supply one through `OpenArtwork`.

## 13.6.5 and 13.6.6 Coordinates and comments

`test_artwork_comments.py` combines noncommuting parent and child transforms with a rotated and translated camera. It checks all three resulting components, projection and clipping, including the z component corrected by EC3 issue 690.

A view comment follows the identity of its target dictionary, even if the same dictionary occurs twice in the view list. Separate dictionaries with equivalent contents stay independent. The tests cover page-local annotation names, cross-page dictionary references, source checksums, isolated print output and ordinary print appearances during an active view. The 3D window warns when a saved comment refers to older model data.

## 13.6.7 Persistent 3D measurements

`test_artwork_dimensions.py` covers the creation-time, user and display unit scales, including independent numerator and denominator changes and incomplete scale groups. Labels use the saved measurement value. Scale factors convert distances measured in model space.

Pixel checks exercise the linear dimension axes and text direction, leader placement, extension lines, angular and radial arcs, radius and diameter prefixes, circle visibility and note boxes. Measurement text keeps its point size as the camera zoom changes. Comment projections follow the selected view and visible nodes. The projection dictionary must refer back to the measurement. EC3 issues 645 and 283 clarify the perpendicular keys and the note association.

The headless viewer check selects, renames and reopens a view's measurement in the model pane. The override belongs to the current window and leaves the original PDF intact.

## 13.7 Rich media

`test_rich_runtime.py` checks private settings and shared content, page focus and visibility events, presentation defaults, geospatial and unit data, and the difference between files referenced directly by an instance and scripts named in the Assets tree. EC3 issues 58, 59, 127, 145, 163, 166 and 284 affect these cases. Direct assets can use a separate file specification for a previously seen embedded stream.

Applications can supply a per-session `IPdfRichMediaRuntime` for script and state events. Each activation asks the host before decoding scripts, passes permitted scripts in order to the same runtime and sends copies of instance state. The recorder tests cover acceptance, refusal, order, configuration changes and mutation isolation. The built-in viewer leaves scripts inactive. A host must provide a suitable isolated ECMAScript interpreter for execution.

`test_rich_presentation.py` covers relative names, placement in both reading directions, animation counts and the static player's use of a locally rasterised page and saved image. The test drives the player with a controlled platform clock. The headless desktop checks confirm that opening or reselecting a view shows the saved snapshot and that the interactive model can be displayed on request. These checks do not certify every platform media codec, device or native window manager.

## Sections 13.6.2 and 13.6.4.3, writing an original normal appearance

`PdfRevisionEdit.ArtworkPoster` requests an incremental save of one inactive 3D appearance. An existing normal appearance requires a separate replacement flag. The new state keeps the prior normal, rollover and down appearances. A private instance uses the initial view and first keyframe. The writer honours modification, annotation and extraction permissions, rejects signed histories, and never invokes an instantiation program. To avoid competing edits to the same dictionaries, page, layer and annotation changes go in a separate revision.

The defaults are 96 dpi and 300 dpi with a detail threshold of 150 percent. The raster sizes include the page's UserUnit. Two locked optional content groups select the lower-resolution image for normal viewing and the detail image for printing, export and higher zoom levels. The default configuration and named configurations keep their existing groups and usage rules. Both bitmaps are losslessly compressed and each has a limit of 8,192 pixels per axis and 12 million pixels.

`test_artwork_poster.py` opens the generated revisions and checks the actual image dimensions selected on either side of the zoom threshold and during print and export. It compares active state before and after generation, renders the inactive appearance and checks opacity over a blue page. PDF 1.7 translucent faces blend with the view background. A transparent PDF 2.0 presentation carries a soft mask. Views with overlays or measurements require a scene renderer. `ArtworkPosterRenderer.Render` in FreeSlate.Skia draws the complete retained scene without inserting a paper background. Unsupported models require an explicit local decoder.

## Sections 13.6.1 to 13.6.3, explicit instantiation host

An application can attach an `IPdfArtworkRuntime` before activation. Each new instance asks the host before decoding a local OnInstantiate stream. The authorization is separate from permission to activate on a page event. No host is attached by the standard viewer, the poster writer or the static print path. External script streams and reentrant callbacks are rejected.

The program can return a set of initial node changes and, for live animation, a frame at an elapsed time supplied by the host. A malformed frame leaves earlier node values intact. Native keyframes can end while the program remains live. Shared 3DRef sessions use one context until uninstantiation. A retained live instance can receive explicit clock updates while all annotations are inactive. Closing the final session releases the context.

`test_artwork_runtime.py` uses four fixed opaque bytes and a recording host. It checks grants, denial before decoding, inactive updates, frame rejection, static programs, reentry and instance disposal. No PDF script is evaluated by these tests. Actual ECMAScript interpretation and isolation require an application-provided runtime.

## Sections 13.2.4.2 and 13.4, supplied assets and poster samples

`PendingMedia` exposes outstanding screen and movie file specifications by media and reference index. `SupplyMedia` accepts a copy of bytes that the caller already holds and returns a stable asset index. A used, copied, foreign or invented request is rejected. Two annotations using the same file specification still require separate grants. There is a per-document budget of 1,024 supplied assets and 128 MiB. No URL or file name triggers a lookup. Media-relative links use the supplied URL when the player supports base addresses. A file path does not inherit the PDF base URL. Embedded data retains the document base fallback.

`test_media_inputs.py` checks the out-of-order binding of two references, source priority, memory isolation, stale and foreign tokens, size rejection and the effect of copy permissions on a protected source. An explicitly supplied movie can provide its local poster. A container that still needs external track data is not playable through this path.

`test_movie_poster_frames.py` covers RGB 5:5:5 and 24-bit rows, 32-bit component ordering, JPEG 2000, dimensions, data reference bounds, poster timing and alpha. The native reader also handles local JPEG and PNG frames and cover art. `ReadMoviePosterPage` offers an explicit fallback decoder a private copy of a self-contained movie, the track and sample numbers and the movie time. The ordinary page path has no decoder hook. A stored normal appearance, false Poster flag or natively usable image takes priority. The recording decoder test checks that the grant expires at the end of the page read. Additional codecs require a suitable isolated host implementation.

## Section 13.5, selecting a slideshow from a widget

`DispatchSlideShow` requires a user activation, down or up event on a widget. The supplied host grants a JavaScript action before decoding, selects a presentation by its exact name and receives the local root and a scoped resource reader. A resource name is always an opaque key. An image or form XObject can be presented as a retained scene. The reader expires when the host returns. No document-open action starts a slideshow.

`test_slide_host.py` checks both editions, a denied unreadable script, direct and additional widget actions, wrong names, unavailable files, an image root and the difference between `../file` and `file`. The test host recognizes a fixed event marker without running any document script. Script interpretation and isolation belong to an explicitly supplied application host.

## Section 13.2.6.1, presentation windows

A host can restrict window modes through `PdfMediaEnvironment.Windows`. The selector rejects a required but unavailable mode and considers the ordinary annotation area for an optional request. The desktop player asks the user before opening a separate or full-screen window for a Screen rendition. It keeps an identifying label, a close control and an Escape route. Its supported modes exclude hidden windows. The application supplies the title prefix and removes control and direction-changing characters from a document title.

`test_media_consent.py` compares the effect of four capability sets on the same ordered renditions. The headless viewer checks both consent paths, the retained identity and a rejected hidden request. The tests do not depend on a real monitor or start a native video player.

## Section 13.6.4.7, STEP identifiers

EC3 issue 156, Table 323a, specifies the node identity in STEP RichMedia content. A host decoder can associate each addressable part with its AP 242 occurrence UUID through `PdfArtworkPart.Identifier`. The session indexes UUID values independently of letter case and rejects ambiguous or missing references before activation. A caption cannot substitute for an identifier. A different RichMedia instance can use the same UUID independently.

`test_artwork_step.py` supplies synthetic decoder output in each of the four registered STEP media type paths. The selected occurrence receives the intended visibility, opacity and node data. Duplicate identifiers and display-name-only matches leave the annotation inactive. These tests cover the PDF binding. Reading a general AP 242 model still requires a host CAD decoder.

### Optional isolated script verification

The [optional Windows test host](pdf-script-adapter.md) covers 12.6 and 13 with synthetic in-memory documents. Its worker is deployed separately. On 19 December 2026 the full isolated run passed 71 checks, including explicit permission, named declarations, scalar field and FDF events, typed commands in an active 3D realm, repeated animation frames, RichMedia script order, instance state and slideshow selection. A silent pipe triggered the independent worker deadline. The harness verified termination and removal of the temporary profile and staged files. Direct worker startup outside the required isolation exited 77 before accepting input.

The portable suite separately passed 13 targeted media and 24 targeted action and field checks. These sets overlap on two command tests. They use recording hosts and test routing independently of an installed evaluator. The script profile has no general Acrobat API, no default activation and no external content loading. Windows OS restrictions and the remaining Win32k compatibility limit are described in the linked host notes.

### Creating and changing 3D comments

The [3D markup editor](pdf-artwork-markup.md) writes checked incremental copies for stored views. It covers both editions of section 13.6.6 and the PDF 2.0 3DC projection association. The 15 new copy tests and 22 related artwork and poster tests passed together on 19 December 2026.
