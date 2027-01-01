# PDF in FreeSlate

See the [edition and clause register](pdf-iso.md) for source locators, the [open work register](pdf-open-items.md) for all partial groups and the [ISO 32000 coverage report](pdf-conformance.md) for diagnostic scope, test evidence and known limitations. Full conformance has not been established.

FreeSlate opens static PDF documents in the engine, exports them as self-contained HTML and draws them with Skia. The desktop [viewer](samples.md#viewer), a sample program, accepts a PDF path, file picker or drop. Both the native Skia and HTML views support **PDF-Optionen** for outlines, optional layers, form fields and search. **Ctrl+F** opens search directly. Field and layer changes stay in memory for the current file revision and follow the view into a static export. **PDF mit Formularwerten speichern…** writes a separate editable revision. Switching files or replacing the source discards unsaved changes. The viewer leaves the input PDF intact. The HTML export is independent of the installed browser. A PDF export reconstructs the appearance using paths, which can change text antialiasing and leave the copy without searchable text. For imported PDFs the exporter buffers the newly generated PDF in memory to restore fractional paper dimensions independently of the raster fallback grid. Keep the original for signatures, original text, document structure, forms and attachments.

Two guides of their own tell how programs change PDF files and what they can make of them:

- [Editing PDF files](pdf-editing.md): `PdfEditSession` opens, changes and saves a file, with undo. It covers pages, text and pictures, comments, links, bookmarks, form fields, watermarks and page numbers, blacking out, hidden data, smaller files, files for archives (PDF/A), passwords, text in scans, tags, and the comparison of two versions.
- [From PDF to Word, Excel and PowerPoint](pdf-conversion.md): `PdfDocument.ToWord`, `ToWorkbook` and `ToPresentation`.

This page is about everything else: reading, drawing, checking and signing, static copies, and the writers that append one kind of change to a file.

## Getting started

```cs
using FreeSlate;
using FreeSlate.Skia;

using var doc = PdfDocument.Open("input.pdf");
Console.WriteLine($"{doc.PageCount} pages, PDF {doc.Version}");
var page = doc.ReadPage(1);
Console.WriteLine(page.Text);
File.WriteAllBytes("first.png", SkiaScene.Png(page.Scene));
File.WriteAllText("first.html", PdfConverter.ToHtml(doc, 1));
foreach (var warning in doc.Warnings)
    Console.Error.WriteLine(warning);
```

Page numbers start at 1. `Open(Stream, password)` reads from the current position and leaves the stream open. Pass a password explicitly for encrypted files. An absent or incorrect password can raise `PdfPasswordException`. Permissions report the raw flag word for the caller. Check `AccessRights` before extracting data or making changes. Use one document per thread.

```cs
PdfConverter.ToFile("input.pdf", "document.html");
using var pdf = PdfDocument.Open("input.pdf");
using var output = File.Open("copy.pdf", FileMode.CreateNew);
pdf.WriteStaticCopy(output, version: "2.0", pages: [3, 1, 3]);
```

In the viewer, choose **PDF 1.7 – statische Kopie** or **PDF 2.0 – statische Kopie** when saving a PDF import. The default is 1.7. Omit `pages` for the whole document. Page numbers start at one. Ordinary copies support repeated pages. Use a new, empty, writable stream. The document and stream stay open. The writer checks copy permission and cancellation before committing. A failure during the destination write can leave a partial stream. The viewer first writes a separate temporary file in the chosen folder and publishes it after a successful flush.

The [visual copy checks](pdf-static-results.md) cover the page tree, contents, cross-reference offsets, gradients, metadata and identifiers. The ordinary static copy represents the active view and is **unencrypted**. Password protection is a separate option. It can expose form values. Glyphs become paths, so the text generally cannot be searched, selected or read by a screen reader. Annotations can contribute visible marks. Signatures, history, layer controls, form objects, embedded files and original document properties do not transfer. A visible redaction mark is not secure deletion. Keep the original.

Both editions support scaled large pages with UserUnit. Use `SkiaScene.Pdf` with explicit `metadata` to supply new properties. Static copies store XML-compatible text and whole-second UTC timestamps, treating an unspecified clock as UTC. Office conversion and PDF/A use their own backend path.

## Creating pages from scan rows

Call `PdfDocument.WriteRasterPages` for raw, top-down rows. The example creates an unencrypted PDF with two pages. Supply exactly `height * ceil(width * components * bits / 8)` bytes for each page. Within a row the components are consecutive, high bits first. The writer sets the physical page size from the resolution.

```csharp
var scans = new[]
{
    new PdfRasterPage(1728, 2200, bilevelRows, BitsPerComponent: 1, Dpi: 200,
        Filters: [new("JBIG2Decode")]),
    new PdfRasterPage(1600, 1200, rgbBytes, "DeviceRGB", Dpi: 300,
        Jpeg: new(Quality: 95, Progressive: true, RestartInterval: 32))
};
using var output = File.Open("scans.pdf", FileMode.CreateNew, FileAccess.Write);
PdfDocument.WriteRasterPages(output, scans, "2.0");
```

Omit `Filters`, `Jpeg` and `Jpeg2000` for lossless Flate encoding. An empty filter list writes uncompressed bytes. JPEG is lossy even at maximum quality. For a profile-managed scan pass the matching source bytes in `IccProfile`. For `CyanMagenta`, supply a CMYK profile for the alternate colour space. The two ink amounts are followed by zero yellow and black. The [scan tests](pdf-pipeline-results.md) cover both PDF editions.

Set `Jpeg2000: true` without `Filters` or `Jpeg` for a reversible JP2 image. Supply `IccProfile` for profiled JPX, including CMYK. The writer records the intended image dimensions and resolution in XMP as well as the image container.

For [vendor colours in JPX scans](pdf-pipeline-results.md#vendor-colours-in-jpx-scans), set `ColorSpace` to `DeviceN` and provide `JpxVendor` with the vendor identifiers, ordered ink names, multichannel input profile and sampled PDF tint table.

To group page dictionaries in Flate-compressed object streams, call `PdfDocument.WriteRasterPages(output, scans, compressObjects: true, version: "2.0")` or add `--object-streams` to the command below. This also stores the directory in a cross-reference stream. Image compression is independent of this option.

The corresponding check command accepts a JSON array on standard input. Each page uses the record fields shown above with base64 strings for byte arrays. This creates a 3 by 3 point page from nine grayscale samples.

```powershell
'[{"columns":3,"rows":3,"samples":"AP8A/wD/AP8A","dpi":72}]' | dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll raster-pages scan.pdf --pdf20
```

## Password protection for a new visual copy

Choose **PDF-Optionen → Dokument → Kopie mit Passwort schützen**. Enter and confirm a password to open the file and a different password for full owner access. Select the edition, printing quality, copy, editing and comment permissions. Local links and bookmarks are optional. The viewer verifies that both passwords can open the created file before saving. Keep the passwords separately. The owner can change or remove these restrictions. Applications decide whether to enforce user permission flags. See [qpdf's encryption overview](https://qpdf.readthedocs.io/en/stable/encryption.html).

```csharp
using FreeSlate;

document.WriteProtectedStaticCopy(output, openingPassword, ownerPassword,
    PdfCopyPermissions.Print | PdfCopyPermissions.Copy,
    version: "2.0", pages: [2, 1], includeLocalNavigation: true);
```

The `FreeSlate.Skia` extension method requires an authorized source and an empty writable destination. It defaults to PDF 2.0 with AES-256 and full user permissions. Select `"1.7"` explicitly for AES-128. The PDF 1.7 passwords must fit 32 bytes of PDFDocEncoding. PDF 2.0 stored passwords use SASLprep and must fit 127 UTF-8 bytes after preparation. In the API an explicitly empty opening password permits opening without a prompt. The viewer requires two nonempty passwords. The new file gets its own identifiers and protection. Encryption of the source does not carry over automatically.

For synthetic checks, `PdfCheck static-copy input.pdf output.pdf --pdf20 --protect` accepts a single JSON object on standard input. Supply string properties `user` and `owner` and an optional integer `permissions` built from `PdfCopyPermissions`. The test command defaults to 1.7 when `--pdf20` is absent. Keep credentials out of command lines and logs. See the [protected output tests](pdf-static-results.md#password-protected-output).

## Certificate recipients and encrypted attachments

Use the `FreeSlate.Skia` extension method with public certificates you have checked for identity and trust. Each selected certificate receives its own operations. Use PDF 2.0 for recipient compatibility. Some readers interpret the earlier byte order in PDF 1.7 as broader rights, including full control. The [envelope comparison](pdf-encryption-results.md#certificate-copies) records the affected cases.

```csharp
document.WriteRecipientStaticCopy(output,
    [new PdfRecipientAccess(first, PdfCopyPermissions.Copy),
     new PdfRecipientAccess(second, PdfCopyPermissions.All, FullControl: true)],
    version: "2.0", includeLocalNavigation: true);
```

For tests, `PdfCheck static-copy input.pdf output.pdf --pdf20 --recipients` takes a JSON array on one line of standard input. Each object supplies `certificate` as base64 of the public certificate in DER form, an integer `permissions` and an optional Boolean `fullControl`. Use a separate input for passwords. Both kinds of static output check the source copy grant.

`PdfDocument.WriteEncryptedPayloadWrapper(output, encryptedPdf, "payload.pdf", "1.10")` creates a PDF 2.0 cover sheet and embeds the entire encrypted input. Omit the last argument if the handler version is unknown. The alias and handler are public. For generated names the byte fallback F can include a standard handler name. Use a public alias independent of the original name. For buffered or renamed inputs use `PdfDocument.WriteEncryptedPayloadWrapperWithOrigin(output, encryptedPdf, PdfPayloadSourceName.Named(originalBaseName))`. Use `PdfPayloadSourceName.Nameless` only if the input never had a filename. Public names are compared with the declared and observed basenames. Omit the alias to obtain a neutral default, randomized when no name is available or a conflict is detected. No check can establish the origin of an arbitrary alias. Prior revisions and clear portions of the original remain part of the attachment. The writer inspects the final directory and protection declaration without opening the inner document. The test command is `PdfCheck payload-wrapper encrypted.pdf new.pdf [name.pdf [handler-version]]`.

To generate a name without accepting a public alias, use `PdfDocument.WriteIndependentPayloadWrapper(output, encryptedPdf, origin)`. Provide the original basename through `PdfPayloadSourceName.Named` or explicitly declare a nameless source. The writer selects a fresh random key, checks it against both declared and observable filenames, and uses the same bytes in the file specification, collection and name tree. It returns an opaque `PdfPayloadNameReceipt`. Keep that receipt inside the creating process. After reopening, `document.MatchesPayloadNameReceipt(receipt)` checks the complete wrapper including any prefix or later revision. It stores no private filename. This establishes how this writer selected the key. It cannot verify an incorrect declaration or the secrecy of metadata inside the source file.

The [payload name audit](pdf-wrapper-closure.md) also supports a detached writer statement verified against an independently supplied public key, and a per-field archive declaration for another producer. Names in the embedded-file tree, F and UF are checked separately against the declared original. A plausible alias alone leaves the audit incomplete. The audit reports its own outcome independently of structural PDF validation.

`PdfCheck payload-independent encrypted.pdf new.pdf` uses the actual input basename and verifies the generated bytes before creating a new file. Use the API with the original name if the input has been renamed. The [publication tests](../tools/PdfCheck/test_payload_independent.py) compare the key, file specification and payload in an independent reader. For existing third-party wrappers the audit verifies ordering and subtree bounds before consulting caller evidence. It also checks repeated escapes and common UTF-8 and UTF-16 encodings.

For an existing PDF 2.0 wrapper, `document.InspectEncryptedPayloadNames(source, lookup)` checks the current primary attachment key and all companion keys. It requires copy permission. The optional lookup receives each key's exact PDF string bytes and can return `Independent`, `Derived` or `Unknown`. An apparent copy of the original name still warrants review even if the caller marked it independent. The report contains counts only.

`PdfCheck payload-privacy wrapper.pdf` reads one JSON object from standard input. Supply `Original` with the original basename, or set `Nameless` to true for a source that never had a name. The optional `Independent` and `Derived` arrays hold the hex encoding of exact key bytes. Keep this input private. Exit codes are 0 for accounted keys, 1 for a known derivation or suspected copy, 2 for invalid input and 3 for missing evidence. The [examples](../tools/PdfCheck/test_payload_privacy.py) cover duplicate and conflicting evidence, companion files and embedded names. The check leaves the payload unopened.

`PdfDocument.OpenWithSecurityHandler(stream, handler)` selects a caller-provided `PdfPrivateSecurityHandler` for private CFM None documents. Its `Authorize` callback returns a `PdfPrivateAccess` or null. Treat the declaration, parameters and input bytes as untrusted and validate the handler-specific format before accepting data. Keep the provider available for later attachment reads. See [events and filter scope](pdf-encryption-results.md#crypt-filters-and-related-files).

## One unencrypted attachment

Use `PdfDocument.WriteUnencryptedAttachmentPdf(output, attachment, "readings.bin", modified, version: "2.0")` for one public file in a new PDF. Set `version` to `"1.7"` for PDF 1.7. The attachment can be a forward-only stream. Supply its actual modification date and, when known, its media type. Set `maximumBytes` to limit the input. All bytes and metadata are public. Use only material authorized for release.

For an unchanged document produced by this method, `PdfDocument.InspectUnencryptedAttachmentPdf(input)` reports the untrusted display name, size, media type, date and PDF version. Use `PdfDocument.CopyUnencryptedAttachment(output, input, maximumBytes)` to export the content to a destination you control. The PDF input must be stable and seekable. Both writers require a separate empty, seekable, truncatable destination. All streams remain open. No filename is resolved and no data are launched. See [large-attachment controls](pdf-annex-review.md#single-attachment-streams).

## Reading stored stream bytes by range

For a stable, seekable, unprotected PDF, call `PdfDocument.InspectStoredStream(input, objectNumber)` to locate the stored data. The result gives the generation, byte offset relative to the input's initial position, length and whether a filter was declared. To copy part of the stream use `PdfDocument.CopyStoredStreamRange(input, objectNumber, offset, count, destination)`. The offset is relative to the first data byte. Keep the two streams separate and supply an empty, seekable destination that supports truncation. Both remain open. The reader restores the source position and attempts to roll back interrupted output.

```powershell
PdfCheck stored-stream input.pdf 4
PdfCheck stored-stream input.pdf 4 0 128 sample.bin
```

The second command creates a new file containing the first 128 stored bytes. Select a count within the reported length. Compressed bytes remain compressed. The [range tests](../tools/PdfCheck/test_stored_range.py) cover offsets beyond 10 GB, referenced lengths and broken extents. This path requires one complete classic directory or a single cross-reference stream with ordinary entries and either no filter or simple Flate compression. It rejects incremental or hybrid indexes, compressed object entries, external data, encryption and Crypt filters. Limits include 500,000 directory entries, 16 MiB for the directory and trailer, and 256 KiB for a target object header. Use the normal reader for page interpretation and validation.

### Streaming lossless decoded bytes

Use `PdfDocument.CopyDecodedStream(input, objectNumber, destination, maximumBytes)` to decode a stream incrementally. For an exact decoded window call `PdfDocument.CopyDecodedStreamRange(input, objectNumber, offset, count, destination, maximumBytes)`. Both return the **complete decoded byte length** as a 64-bit integer and take an optional final cancellation token. The same source, destination and index conditions apply as for stored ranges.

```powershell
PdfCheck stored-stream input.pdf 4 --decode 8388608 contents.bin
PdfCheck stored-stream input.pdf 4 --decode 8388608 256 128 window.bin
```

The first command writes up to 8 MiB and the second writes exactly 128 bytes starting at decoded byte 256. Both commands require a new file. Both fail if the complete decoded stream exceeds 8 MiB. A clear unfiltered window uses a direct seek. A filtered window processes the entire stream to verify all end markers, lengths and zlib checksums even after the requested bytes are available. Cancellation, malformed data, short output and transfer errors trigger a rollback. Use a destination that can truncate reliably.

The range path accepts up to 16 directly declared Flate, ASCIIHex, ASCII85, RunLength and LZW filters in order, including both LZW early-change modes and TIFF or PNG prediction. Each intermediate stage is limited to twice the requested maximum plus 64 KiB, capped at the signed 64-bit maximum. Predictor rows share an 8 MiB buffer budget across the chain, with up to 32 components and 1,000,000 columns. Choose a practical maximum for the intended workload. Untrusted files still require time and disk limits. Image-specific codecs, indirect filter declarations and protected inputs require other APIs. Ordinary page loading retains its existing safety limits.

## Export with local navigation

The viewer also offers **PDF 1.7 - mit Lesezeichen und internen Links** and **PDF 2.0 - mit Lesezeichen und internen Links**. Both choices keep the visual page and rebuild local bookmarks, links, named destinations and page labels. Static copies remain the default. Keep the source open in code while writing the selected scenes.

```cs
using var pdf = PdfDocument.Open("input.pdf");
using var target = File.Open("linked.pdf", FileMode.CreateNew);
pdf.WriteStaticCopy(target, version: "2.0", includeLocalNavigation: true);
```

Use distinct pages from the same document. The writer remaps included targets into the output page tree and transforms destinations and link rectangles for rotations, offsets and scaling. It keeps grouping headings with surviving descendants, outline text, supported styles and expansion state. It skips destinations on omitted pages and links hidden in the active view. A resolved name, structure element or document part can supply an explicit page destination. Relative page steps use the original order. Links to excluded pages disappear. The output excludes action chains, launch commands, external targets and scripts. It does not preserve the source structure tree, original forms, signatures or attachments.

The [navigation copy report](pdf-navigation-copy-results.md) lists which labels, names and interactions survive, with tests for every supported view mode. Label ranges follow the selection. Names and bookmark titles can contain sensitive information even if the corresponding text is invisible on the page.

A local PDF 2.0 structure destination uses the first marked content or object reference under the target element, following its children in reading order. An empty target selects page one. An invalid target falls back to the ordinary destination. `PdfDestination.StructureObjectNumber` identifies the resolved structure element. `PdfDocument.ViewTarget` returns the [view and coordinates](pdf-interaction-results.md) after applying crop, rotation and user unit. Both viewer backends honor the zoom and fit mode.

## Checking a PDF

In **PDF-Optionen → Dokument → PDF prüfen** the viewer checks the stored file, independently of any changes to form fields or layers. Select a finding to see its diagnostic code and clause. **Zur betroffenen Seite** navigates to a finding with an available page number.

```cs
var report = PdfDocument.Validate("input.pdf");
Console.WriteLine($"{report.Outcome}   {report.PagesExamined}/{report.PageCount} pages");
foreach (var issue in report.Issues)
    Console.WriteLine($"{issue.Clause}   {issue.Code}   {issue.Page}   {issue.ObjectNumber}   {issue.Message}");
```

For a file with multiple saves, `report.HistoricalFiles` lists [earlier structure checks](pdf-file-results.md) in chronological order. Each entry has its own object numbers, byte length, findings and completion flag. Use `ValidateRevision(number)` for the page programs effective at a particular save.

Use `report.ContentPrograms` for [program counts by role](pdf-content-results.md) and `report.ContentOperators` for the operators actually read. These counts include hidden and alternate uses. An invocation that finishes with a reported error still contributes to the finished count. A shared stream can execute multiple times with different page resources.

The viewer lists compatibility and authoring advice after the diagnostics. In PDF 2.0 the first occurrences of inherited page resources, unused named resources and shared dictionaries with different selections appear here. See [content programs and resources](pdf-file-results.md#content-programs-and-resources). In code, read `report.PortabilityAdvice` for the first example of each concern. The advice has no effect on `Issues`, `Completed`, `Outcome` or the CLI exit status. It covers some common architectural limits on names, numbers, content strings, graphics state nesting and DeviceN components. For both editions the reader reports line layouts that can complicate index reconstruction, including an apparent endstream delimiter in stored data. For PDF 1.7 it also checks MediaBox dimensions, thumbnail dimensions and explicit destination zoom. See the [limits review](pdf-iso.md#architectural-limits-and-portability).

The stream overload leaves its input open. `ValidateWithCertificate(stream, certificate)` accepts a supplied recipient. These calls use separate document instances and accept cancellation tokens. They never execute actions. Recovery during opening remains available to the renderer and is reported as a finding during validation.

For [name registration checks](pdf-registration-closure.md), supply `PdfValidationOptions.Registrations` or call `ValidateWithRegisteredNames`. `InspectAllTypes` includes ambiguous dictionary keys and objects outside the reachable page graph. `RequireExactNames` requests an individual decision for each nonstandard name in the appropriate role. A matching prefix alone is insufficient. Supply `PdfRegistrationSource` to bind the evidence to the entire PDF byte sequence, including any leading bytes. On mismatch, the validator discards both approvals and denials and reports incomplete checking. Review `NameRegistrationChecks` alongside the ordinary findings.

| CLI result | Meaning |
|---|---|
| 0, NoViolationsDetected | The implemented checks completed without detected errors. Other requirements may still be violated. |
| 1, ViolationsFound | A check found an error. Check `Completed` separately for processing limits. |
| 2 | Invocation, input or file access failure, or directory with no PDFs. |
| 3, Incomplete | A limitation prevented a complete run of the implemented checks. Examples include unavailable credentials and substitute fonts. |

`PdfCheck validate` accepts a path to one file or a directory. A directory produces one JSON line per distinct SHA-256, with a relative path, hash and nested report. It skips reparse points. An I/O failure takes precedence over a finding, then incomplete processing. `ByteOffset` refers to the source file. Operator diagnostics within decoded streams instead identify the decoded offset in the message. By default the active document retains up to 8,192 issues. Earlier revisions share a separate budget of 8,192 issues. Omitted findings are counted and make the respective checks incomplete.

Opening indexes the cross-references and walks the page tree, keeping the source in memory. Rendering is on demand. A retained scene contains geometry and encoded images, and remains usable after the document is disposed. `ReadPage` also returns glyph origins in page points, Unicode in content order and annotation information. The text is intended for inspection and search. Columns, bidi ordering, text represented as paths, missing Unicode maps and ligatures may prevent accurate extraction. `ToScenes`, the viewer and all-page HTML materialize the full document. For large inputs use individual pages.

For repeated runs, [corpus.py](../tools/PdfCheck/corpus.py) aggregates validation JSONL by SHA-256 across directories. It counts affected files separately from individual findings, reports outcome transitions, and compares only identical file contents. With `--require-progress`, missing documents, fewer examined pages or a newly incomplete check cause exit code 1. An unreadable input or inconsistent duplicate report causes exit code 2. Additional findings from new rules appear in the report for review. The separate fields `filesWithPortabilityAdvice` and `portabilityAdviceByFile` count documents with advice and documents per advice code. Reports from older builds without this field have no recorded advice.

```sh
python -B tools/PdfCheck/corpus.py current.jsonl --baseline previous.jsonl --require-progress --out artifacts/pdf/corpus.json
```

### Local fonts and diagnostic resources

The viewer and PdfCheck ship Arimo CF, Tinos CF, Curunír CF and Countersign in `Pdf/Fonts` under the application directory, together with the font licences. The reader uses the shared [Office metric twin registry](../src/FreeSlate/Fonts/MetricTwins.cs) when a requested family is unavailable. Embedded PDF programs retain priority. A library host can supply its own trusted inventory or use an existing `FontLocator` with in-memory faces.

```cs
var fonts = new FreeSlate.Fonts.FontLocator([trustedFontDirectory], []);
using var input = File.OpenRead("input.pdf");
using var document = PdfDocument.OpenWithFonts(input, fonts);
var page = document.ReadPage(1);
input.Position = 0;
var audit = PdfDocument.ValidateWithOptions(input, new PdfValidationOptions
{
    Fonts = fonts,
    IssueCapacity = 32768
});
foreach (var face in audit.LocalFonts)
    Console.WriteLine($"{face.Name}  {face.Checked} matched  {face.FittedToStandardBox} fitted  {face.Unverified} unresolved");
```

Local measurement compares each used simple glyph with the declared advance, allowing one unit per thousand units of the em for rounding. A standard PDF 1.x face may legitimately omit the metric group. In PDF 2.0 the same omission remains a file error even when standard metrics allow display. `Reference` distinguishes declared widths, standard defaults, recovery and an internally generated appearance.

For a matching local face with a different advance, the reader can fit the ink to a [standard glyph box](../src/FreeSlate/Pdf/StandardGlyphFit.cs) if the expected advance agrees with the independent core metrics. This preserves PDF text positioning and the original character code. `FittedToStandardBox` counts these uses separately from unmodified matches in `Checked`. `MaximumAdvanceDifference` retains the raw discrepancy. An inkless space placed solely by `MissingWidth` has its own `BlankSpaceOverrides` count. Missing visible glyphs, unknown substitutes and unsupported differences still leave a limitation. Matching metrics do not establish outline identity. Opening the document for display still exposes substitutions in `Warnings`.

`PdfValidationOptions.CmykProofProfile` accepts a caller-selected CMYK profile with usable transforms in both directions. The report records its SHA-256. It leaves the document's output intents unchanged. Set `IssueCapacity` from 1 through 65,536 for the active revision. If the limit is reached, read `OmittedIssueGroups` and check `Completed` independently of `Outcome`. See the [diagnostic review](pdf-diagnostic-review.md) for reproduction commands and findings.

For a joint check, set `ExternalStreams` and `Registrations` on the same options instance as `Fonts`. The command below uses two trusted font directories, an optional registry and explicitly supplied bytes for object 4, generation 0. Put any `--external` groups last. Omit unused arguments. The proof profile position accepts `-` and the inventory can be `system` or up to 16 directories.

Use the same inventory for display by passing `--font-directory dir` once per directory to `inspect` or `render`, after any positional numbers and before other options. To supply both kinds of data in code, use `PdfDocument.OpenWithFonts(input, fonts, password, certificate, streams)`. The reader uses the selected inventory for rich fields as well as page content.

```sh
PdfCheck validate-with-options file.pdf 32768 - fonts-a fonts-b --registered-names registry.json --external 4 0 content.bin
PdfCheck render file.pdf output 144 1 --font-directory fonts-a --font-directory fonts-b --external 4 0 content.bin
```

### PostScript resource advice

For PDF 1.7, validation inspects each reachable resource scope, the primary program and its Level 1 alternative. The [static audit](pdf-postscript-closure.md) separates possible token matches from reachable font lookups. A proven unconditional lookup of a prohibited listed font yields `postscript.fontKind`. Unresolved use in a mixed or unknown inventory yields `postscript.fontUseUnresolved` and prevents completion. Lexical matches alone remain advisory. The audit observes copy permissions and bounds inspection to 64 scopes, 64 program visits and 8 MiB of program data. FreeSlate never runs these programs. PDF 2.0 rejects PostScript XObjects separately.

For a more restrictive read, call `document.ReadPostScriptWithListedFonts(page, resourcePath, languageLevel)`. It checks the selected program bytes before returning them. Each `findfont` must resolve to one listed Type 1 or TrueType BaseFont in the applicable resource dictionary. The [supported subset](../src/FreeSlate/Pdf/PostScriptListedFonts.cs) includes literal operands, simple stack operations, explicit font selection, text and path construction. A show operation needs a checked current font. The checker follows bounded if and ifelse branches, checking both arms for unknown conditions. General procedures, computed execution, external input operators, ambiguous names and incomplete scans prevent extraction. Static inspection can still report [candidates](../tools/PdfCheck/test_ps_listed.py) through operations such as `roll` and `getinterval`. Use `PdfCheck ps-listed input.pdf 1 2 FormName ProgramName` to check a nested resource on page 1 for language level 2. A positive result covers font references in the restricted grammar only. The program remains untrusted.

A trusted monitor can supply a [font log for one invocation](pdf-postscript-closure.md#checking-a-recorded-invocation). The audit binds the record to the entire PDF, the selected decoded program and its resource context. The result does not change validation or extraction. No PostScript interpreter or device connection is involved.

### Explicit external stream data

The default reader never opens a path or URL taken from a stream's F entry. An application can supply encoded file data for one stream in the current revision. Use the stream number and generation, as distinct from the number of the file specification. The active filter list then comes from FFilter. Embedded file data already available through EF cannot be replaced. The PDF signature does not establish the provenance of the separately supplied data.

A fixed input is a snapshot. To refresh changing data use `PdfExternalStream.FromProvider(17, 0, () => ReadApprovedBytes())` with a trusted callback returning `ReadOnlyMemory<byte>`. It receives no file name or URL. With V true each decoding requests fresh data, including nested embedded carriers. A nonvolatile stream can reuse the decoded bytes. Availability checks alone do not invoke the callback.

```cs
var sources = new[] { new PdfExternalStream(17, 0, File.ReadAllBytes("verified-payload.bin")) };
using var input = File.OpenRead("input.pdf");
var report = PdfDocument.ValidateWithExternalStreams(input, sources);
Console.WriteLine(report.Filters?.SuppliedExternal);
input.Position = 0;
var document = PdfDocument.OpenWithExternalStreams(input, sources);
```

With PdfCheck append `--external 17 0 verified-payload.bin` to a single-file `validate` or `render` command. Repeat for distinct streams. The [filter comparison](pdf-pipeline-results.md) explains the inspection counts, missing data and resource bounds.

## Measuring drawings and maps

Use default PDF user coordinates before the page display transform. The first point selects a viewport. A missing scale, or a more recent viewport that covers the first point and defines no rectilinear measure, returns null. Pages start at one.

~~~csharp
using var drawing = PdfDocument.Open(path);
var segment = drawing.MeasurePage(1, 24, 40, 100, 92);
Console.WriteLine(segment?.Distance?.Display);
var position = drawing.MapPosition(1, 24, 40);
Console.WriteLine(position?.Display);
~~~

Read a PDF 2.0 registration from an image, form XObject or 3D annotation with `MapRegistration(objectNumber)`, or a viewport with `PageMapRegistration(page, zeroBasedIndex)`. The result includes control points, coordinate definitions and available numeric point attributes. `Locate` returns both the original and the supported display positions. To convert a point separately, use `sourceCrs.ConvertTo(targetCrs, point)`. See [measurements and geospatial registration](pdf-image-results.md#measurements-and-geospatial-registration) for coordinate order, measurement units, copy permissions and conversion limits. The validation report gives image and registration counts without returning map values.

## Saved revisions

The **Dokument** tab lists incremental saves when the reader can identify more than one. The newest appears first. Select a save for **PDF prüfen** or **Fassung als eigene Datei speichern**. The page view stays on the current document. Navigation from an older finding is disabled because its page numbers may have changed. The copy operation requires a new file name and ignores unsaved layer and field changes.

Choose **Signaturdaten prüfen** to check signatures on the selected save. The panel separates signed byte integrity, signature timestamps and the effect of later modifications under the signed rules. A removed signature is reported even if the current form no longer contains it. Timestamps remain unverified time claims until a separate path and evidence check. Results clear whenever the selection changes.

An extracted revision is an original byte prefix. It may contain old values, removed content, attachments, scripts and earlier versions of the document. Handle these copies as sensitive originals. This operation does not sanitize a file or redact text.

```cs
using var pdf = PdfDocument.Open("input.pdf");
foreach (var save in pdf.Revisions)
    Console.WriteLine($"{save.Number}  {save.CrossReferenceKind}  {save.ByteLength}");
if (pdf.Revisions.Count > 1 && pdf.Revisions[0].ByteLength.HasValue)
{
    using var first = pdf.OpenRevision(1);
    var report = pdf.ValidateRevision(1);
    using var copy = File.Open("original-save.pdf", FileMode.CreateNew);
    pdf.WriteRevision(1, copy);
}
```

`Revisions` follows the active Prev chain in chronological order, starting at 1. The initial sections of a linearized PDF and supplemental hybrid sections are grouped. An index recovered by scanning yields no history. A missing verified end produces a null byte length and prevents extraction. A prefix ends after the matching %%EOF and its optional line ending. The line ending could have been added during the next save. No search for orphaned saves is attempted.

An enclosing stream can contain bytes before a PDF 2.0 header. `HeaderByteOffset` reports their count. PDF offsets, revision byte lengths, signatures and hint addresses start at the header. Source digests, revision streams and incremental copies retain the enclosing bytes. A linearized session reports physical read positions and counts from the caller’s initial position.

`OpenRevisionStream(number)` returns a read-only view that retains the original byte array. Supply the original credentials again when reopening encrypted data. For recipients, pass this stream to `OpenWithCertificate`. `ValidateRevision` examines one prefix. The ordinary `Validate` checks the current input including trailing data and compares effective versions across saves within a cumulative 128 MiB budget for earlier catalogs. `history --validate` also examines each historical save independently with a cumulative 512 MiB input budget. Missing reports have a null entry and set `Incomplete`. Inspect `VersionDowngrades` and individual findings separately.

### Save several changes together

In **Dokument** expand **Änderungen in neuer Fassung speichern**. Select the form and layer changes to keep. To change the title, enable **Dokumenttitel ändern**. Enter a one-based page number and choose its new absolute angle or **Beibehalten**. To add a note, choose **Kommentar mitspeichern**, choose the placement and supply the author and text. Where copying is permitted, **Kommentare der Seite lesen** loads the stored discussions on that page. Choose a message before writing a reply or select the original message to change a review state. Selecting another page clears the target. An annotation is not an electronic signature.

**Neue PDF-Fassung speichern…** writes a separate file. Existing targets are refused. The viewer reopens the unchanged original with the same credentials and stages the edits. It reopens the result to check the original digest, revision count, signature restrictions and the requested changes before publishing it. **Earlier values, hidden data and attachments remain recoverable in the new file.** Keep it as private as the original.

```cs
using var pdf = PdfDocument.Open("input.pdf");
var change = new PdfRevisionEdit
{
    Pages = [new(1) { Rotation = 90, CropBox = new PdfPageRectangle(12, 12, 584, 830) }],
    Metadata = new() { Titles = new Dictionary<string, string> { ["x-default"] = "Review copy" } },
    SaveLayerChanges = true
};
using var data = new MemoryStream();
pdf.WriteIncrementalCopy(data, change);
using var target = File.Open("review.pdf", FileMode.CreateNew);
data.WriteTo(target);
```

The example assumes suitable input paper. Boxes are in unrotated PDF default user space. An explicit change can also set `MediaBox`, `TrimBox`, `BleedBox`, `ArtBox` and `UserUnit`. Specify one entry per affected page. Optional members `SaveFormValues`, `Collection`, `Notes` and `NoteChanges` use the same update. In `PdfNoteEdit` the optional `ReplyTo` indexes the previous version's page annotation array from zero. The [incremental writer report](pdf-incremental-results.md) covers authorization, storage and interoperability limits.

The writer normally stores `Prev` as a direct byte offset. For a reader that expects the indirect spelling in PDF 1.7 Table 15, set `LegacyIndirectPrevious = true` on an unsigned, classic PDF 1.7 update. This option requires document modification rights and refuses cross-reference streams, compressed output and PDF 2.0. Keep the default for general interchange. pypdf 6.13.2 fails to open the indirect variant.

Use `TargetVersion` to raise the catalog version in the same revision. For example, on a suitable unsigned PDF 1.4 source the following edit can add notes in compressed objects. The existing header stays intact. The saved catalog declares PDF 1.5.

```json
{
  "TargetVersion": "1.5",
  "CompressObjects": true,
  "Notes": [{"Page": 1, "Rectangle": {"Left": 20, "Bottom": 30, "Right": 40, "Top": 50}, "Author": "Ada", "Contents": "Check the page number"}]
}
```

With the API, use `pdf.WriteCheckedIncrementalCopy(output, change, password, recipient)` to check the assembled revision before writing. Both credentials are optional. For an encrypted source supply the appropriate reopening credential. `ExtensionUpdates` replaces complete declarations by prefix. Check the returned report for unverified extension semantics.

```sh
dotnet run --project tools/PdfCheck -- amend input.pdf review.pdf changes.json
```

To replace the text of one existing note and remove another from the current view, use the following `changes.json` with a suitable source. The same values apply to `PdfNoteChange`. Page numbers are one-based. Each index counts all entries of the original page's Annots array from zero, including non-note entries. The optional `ExpectedName` checks the annotation's NM identifier. A replacement discards stale rich text. **Earlier text remains recoverable from the saved copy.** Never use an incremental update for redaction.

```json
{
  "NoteChanges": [
    {"Page": 1, "Index": 2, "ExpectedName": "proof-3", "Contents": "Check the heading"},
    {"Page": 1, "Index": 0, "Delete": true}
  ]
}
```

For both new and changed notes, `ContentEncoding` can be `Automatic`, `Utf16BigEndian`, `PdfDocEncoding` or, in PDF 2.0, `Utf8`. The default writes ASCII where possible and otherwise UTF-16BE. For instance, this PDF 2.0 replacement includes explicit language changes.

```json
{
  "NoteChanges": [{
    "Page": 1, "Index": 0, "Contents": "Ä😀花", "ContentEncoding": "Utf8",
    "ContentLanguages": [
      {"Start": 0, "Length": 3, "Language": "de-DE"},
      {"Start": 3, "Length": 1, "Language": "ja"}
    ]
  }]
}
```

Count UTF-16 code units in the input before normalizing line breaks. After an optional unmarked prefix, the runs cover the remainder in order. A break inside a surrogate pair or a CRLF pair is invalid. `CommentThreads` returns the explicit runs in plain comment text. The standalone `PdfTextString.Encode` method returns unfiltered bytes without PDF delimiters. See [string and date checks](pdf-metadata-results.md#string-and-date-checks).

Example `changes.json` for a PDF with a form field called `given` and a user-switchable layer at index 1.

```json
{
  "Pages": [{"Page": 1, "Rotation": 90}],
  "Fields": {"given": ["Ada"]},
  "Layers": {"1": true},
  "Metadata": {"Titles": {"x-default": "Review copy"}}
}
```

### Save page rotations in a new revision

An [editing session](pdf-editing.md#pages) turns pages as well, among everything else it can do with them, and saves a complete new file or a revision. For this change alone the API and PdfCheck can append a rotation update to a copy of the input. Specify one-based page numbers and absolute clockwise angles in multiples of 90. Negative angles wrap around. Unchanged angles produce an exact copy without an extra save.

```cs
using var pdf = PdfDocument.Open("input.pdf");
using var update = new MemoryStream();
pdf.WritePageRotations(update, new Dictionary<int, int> { [1] = 90, [3] = 270 });
using var output = File.Open("rotated.pdf", FileMode.CreateNew);
update.WriteTo(output);
```

The destination stream must be empty. PdfCheck reserves a new path only after preparing the update. The original bytes, previous revisions, unmodified objects and unknown dictionary entries remain in the file. **Old content is still recoverable.** Use this operation only when that is intended. It ignores in-memory field and layer changes. The desktop export command still creates a static copy.

The writer replaces the relevant page dictionaries, updates [Info and XMP modification timestamps](pdf-metadata-results.md#writing-a-copy), and appends a table or stream with a link to the previous index. It keeps an existing permanent ID and changes the second ID. Updates to a linearized input do not regenerate its hints. An encrypted file requires page assembly permission. Updates retain the security handler, crypt filters and permanent identifier, including when promoting a compressed page to an individual encrypted object. Input with recovered offsets, an inconsistent revision chain, permission dictionaries, recognized signed forms or XFA is unsupported. Ambiguous metadata cannot be updated. The rotation operation refuses signed documents. A possible earlier signature triggers a check of the stored revisions.

## Presentation and protected attachments

`document.RequirementAssessment` lists the processor's capability decision and applied penalty for each declaration. The built-in policy uses the PDF 2.0 default of 100 for an unmet requirement with no explicit penalty. A total over 100 stops page presentation. `PdfCheck requirements input.pdf` returns the assessment without rendering and exits with 3 if presentation is blocked. File diagnostics remain available. PDF 1.7 has no numeric penalty computation. The assessment never runs a handler or script. See [document requirements and script dispatch](pdf-interaction-results.md#document-requirements-and-script-dispatch) for explicit event sessions, named handler suppression and checked changes to `PdfRevisionEdit.Requirements`.

A document with Identity for ordinary streams and strings can be opened without a certificate when its public-key filters authorize only on EFOpen. Inspect `attachment.RequiresRecipient` and supply the intended private-key certificate to `document.ReadAttachment(index, recipient)` for that read. A locked payload cannot be read or verified through the ordinary overload. A successful per-read grant leaves the payload locked. The processor never selects certificates from a system store. `PdfCheck attachment-access input.pdf` uses the existing explicit PEM variables for a per-read check, reporting digests only for accessible payloads.

`PageThumbnail(page)` and `AttachmentThumbnail(index)` return local stored images independently of page rendering. The decoder limits individual thumbnails to 4,194,304 pixels. Validation also limits the combined thumbnail pass to 64 million pixels. Neither limit is a PDF format rule.

### Opening a PDF

The Viewer reads the initial layout, page, title preference and panel choice from the catalog. Use **Seitenleiste** to switch between page previews, bookmarks, layers and attachments. Previews render the visible rows on demand. A bookmark can follow a local destination. The attachment list is passive and extraction requires an explicit save to a new file, the copy grant and any necessary access credentials. For a full-screen request, the window opens with its ordinary panel and offers **Präsentation starten**. A file cannot force a full-screen takeover. Reloading the same view keeps a deliberate panel change or dismissal.

**Web-Originalgröße** applies the current page's preferred Web Capture magnification if available in the supported viewer range of 5% to 6,400%. The declared value is available as `document.PreferredZoom(page)` or `document.PageInfo(page).PreferredZoom`. Neither the zoom hint nor the name of an instantiated template is inherited.

Use `document.CatalogLanguage` for the text language inherited from the catalog. The empty string means unknown. `document.Language` is a descriptive field that can also use XMP when the catalog entry is absent. Language information on a structure element or marked span takes precedence for its text. See [viewer checks](pdf-interaction-results.md#catalog-opening-panels) and [page structure](pdf-file-results.md#document-catalog-and-page-tree).

## Portable collections

Read `report.Attachments` for file reference, integrity and schema counts. Call `ValidateEmbeddedDocuments()` on an open document for [bounded, local checks of nested PDFs](pdf-attachment-validation-results.md). The default validation pass checks only the outer document and its stream metadata.

Read `Collection` for a portfolio snapshot. Use `EditCollection()` for an independent browser and editor, or `EditCollection(create: true)` to add a portfolio to a PDF 1.7 or 2.0 document. The desktop viewer offers the [portfolio controls](pdf-collection-results.md) on opening and through the document options.

```csharp
using var pdf = PdfDocument.Open("portfolio.pdf");
var editor = pdf.EditCollection();
editor.Navigate(editor.RootFolderId);
foreach (var entry in editor.Items(recursive: true))
    Console.WriteLine(entry.FileName);
editor.SetLayout("T");
using var copy = File.Open("tiles.pdf", FileMode.CreateNew, FileAccess.Write);
editor.Save(copy);
```

`OpenItem(id)` opens a nested local PDF with its own lifetime and credentials. Writing a copy retains old revisions, including the contents of removed files. An update checks permissions and refuses unrestricted changes to signed documents. See [measurements and bounds](pdf-collection-results.md).

### Encoding an attachment

Pass complete filter names in **decoding order**. This example compresses the original bytes with Flate and then wraps the result in ASCII85. The member's size and digest cover the original bytes. The stored stream length covers its encoded bytes including any encryption applied on save.

```csharp
using var pdf = PdfDocument.Open("portfolio.pdf");
var editor = pdf.EditCollection();
byte[] data = File.ReadAllBytes("report.csv");
editor.AddFilteredFile("report.csv", data,
    [new("ASCII85Decode"), new("FlateDecode")], "text/csv");
using var output = File.Open("with-report.pdf", FileMode.CreateNew, FileAccess.Write);
editor.Save(output);
```

For LZW or Flate with a predictor, supply whole rows and set `Colors`, `BitsPerComponent` and `Columns` to match the row layout. For bitonal scans, use `new PdfLosslessFilter("CCITTFaxDecode", Fax: new(1728, K: -1))` with 216 bytes per row and white bits set to one. For an exact-symbol JBIG2 stream with the same pixel convention use `new PdfLosslessFilter("JBIG2Decode", Jbig2: new(1728))`. The [filter tests and limits](pdf-pipeline-results.md) describe row padding, filter order and how to reproduce the checks.

On a PDF 2.0 document, supply the original modification time and choose the relationship from the source material. For example, a chart on page 2 can refer to an embedded CSV file. An extension-based companion can be added in the same edit.

```csharp
using var pdf = PdfDocument.Open("charts.pdf");
var editor = pdf.EditCollection(create: true);
var id = editor.AddAssociatedFile("data.csv", File.ReadAllBytes("data.csv"), "Data",
    File.GetLastWriteTimeUtc("data.csv"), "text/csv", "Measurements",
    catalog: false, pages: [2], filters: [new("FlateDecode")]);
editor.AddRelatedFile(id, "idx", File.ReadAllBytes("data.idx"));
using var output = File.Open("linked.pdf", FileMode.CreateNew, FileAccess.Write);
editor.Save(output);
```

`AddRelatedFile` also works for ordinary PDF 1.7 and 2.0 collection files. Pass the extension without a period. The writer derives the related names from the generic spelling and stores them only as PDF metadata. See [collection tests and restrictions](pdf-collection-results.md).

## Early preview, search and form data

```cs
using var input = File.OpenRead("input.pdf");
var preview = PdfDocument.TryReadLinearizedPage(input);
if (preview != null)
    Console.WriteLine($"First display page {preview.Header.FirstPage}, read {preview.BytesRead} bytes");
using var document = PdfDocument.Open(input);
foreach (var hit in document.FindText("total amount").Take(20))
    Console.WriteLine($"{hit.Page}  {hit.Preview}");
```

The optional preview reads the leading 1,024 bytes or the available bytes, then the remainder through the end of the designated first-page section. It restores the stream position. It needs a seekable input with a known length, a direct first-page index, and resources present in that section. It returns null for an unavailable preview. A password challenge may still be raised. The first page may be other than page 1. The overload `PdfDocument.TryReadLinearizedPage(input, pageNumber, password)` uses one-based document order. It reads the main index, then the requested group, shared objects and any additional indexed dependencies. An explicit first-page request can use the main index too. Both overloads restore the stream position. A numbered preview may need most of the file. The range reader limits additional retrievals to 4,096 ranges within the 128 MiB input budget. `BytesRead` includes repeated reads.

`document.ReadLinearizationHints()` returns null for an absent or stale header. A malformed hint table can raise `InvalidDataException`. Page and group offsets are physical, content offsets are relative to the page group, and shared IDs are zero-based. The first page in the table may correspond to a later page in logical order. The optional group signatures are metadata and never authorize substitution of local data.

```powershell
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll hints input.pdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll preview input.pdf page3.png 3
python -B tools/PdfCheck/linearization_compare.py spec --out artifacts/pdf/linearized-comparison.json
```

Use a full open for navigation, structure, signatures and later revisions.

`FindText` yields literal matches in page order with original UTF-16 offsets. It folds consecutive whitespace for matching. Use `matchCase: true`, `logicalOrder: true` or a cancellation token as needed. The viewer limits its result list to 500 matches and jumps to a matching page. Scans without a text layer require separate OCR.

```cs
using var form = PdfDocument.Open("form.pdf");
form.SetFieldValue("order.name", "Ada");
form.SetFieldValues("colors", "blue", "green");
using (var data = File.Open("values.xfdf", FileMode.CreateNew, FileAccess.Write))
    form.WriteXfdf(data);
using (var savedCopy = File.Open("editable.pdf", FileMode.CreateNew, FileAccess.Write))
    form.WriteFormRevision(savedCopy);
File.WriteAllText("filled.html", PdfConverter.ToHtml(form));
using (var output = File.Open("filled.pdf", FileMode.CreateNew, FileAccess.Write))
    SkiaScene.Pdf(PdfConverter.ToScenes(form), output);
form.ResetFieldValues();
using var saved = File.OpenRead("values.xfdf");
form.ReadXfdf(saved);
```

Use the names in `Fields` and the export strings in `ExportValues`. `Choices` holds the corresponding display strings for choice fields. Text, editable combos, selection lists, checkboxes and radio groups are supported. Filling validates field type, read-only flags, choice membership, single-line and maximum-length constraints. Use `SetFieldSelection` for duplicate export values. Plain assignments skip events. `EditField` and `EditSelection` request validation and calculation from an explicit handler. In the viewer, **Standardformeln und Eingabeprüfungen anwenden** enables the built-in helper subset. `ResetFieldValue(name)` restores the stored appearance and original value. `ReadXfdf` accepts a field-only projection with the Adobe XFDF namespace, rejects unknown or ambiguous names and rolls back a failed batch. It never follows external references. `WriteXfdf` omits password, no-export, read-only, signature and push button fields. Treat form data and static copies as sensitive.

In **PDF-Optionen → Formular → Formulardaten laden und speichern**, choose an FDF or XFDF file to import field values. The dialog shows the source's FDF status message if present. **Übernehmen** applies the changes to the view. Saving the filled PDF creates a separate revision copy. **Werte speichern** writes a new unencrypted data file. Choose the `.fdf` or `.xfdf` extension explicitly. The standalone exports omit passwords, private XFA data, populated file selectors, signatures, push buttons and fields marked NoExport.

The `fdf-fields`, `fdf-pages` and [`fdf-annotations`](pdf-form-results.md#importing-page-comments-from-an-fdf) commands create separate structural revisions. Use the last one for passive page markup only. An imported redaction mark leaves the underlying content readable.

[PDF form editing and exchange](pdf-form-results.md) documents event order, linked widgets, passive FDF import, protected revisions, signing restrictions, offline submission and the independent checks. The editable copy can contain earlier versions of a field and all earlier signed or encrypted data. Keep it private. The following commands create new local files.

```powershell
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll save-form form.pdf edited.pdf --set order.name Ada
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll inspect edited.pdf --fdf-out answers.fdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll save-form form.pdf replayed.pdf --fdf-in answers.fdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll fdf-fields form.pdf changes.fdf updated.pdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll fdf-pages original.pdf templates.fdf appended.pdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll fdf-annotations base.pdf markup.fdf reviewed.pdf
```

## Permissions and print copies

Read `document.AccessRights` for effective `PdfAccessRights` and `document.Permissions` for the original flags. The effective principal distinguishes an owner, a user, a public-key recipient, embedded-files-only protection and an unprotected document. A certificate supplied to read one protected attachment does not authorize later reads. Signature transform restrictions require separate checks.

Reusable scenes and pages, HTML, static export, text, structure, field and XFA data, XFDF, stored thumbnails, media, embedded payloads and resource forks require `CanCopy`. A refusal raises `UnauthorizedAccessException`. The native viewer still draws a restricted page in memory. Browser view would create a reusable HTML copy on disk, so the viewer uses its native renderer for such files. Search can return locations with empty previews. `AccessibilityText(page)` reads text in logical order subject to the separate assistive permission. Form changes and data import require `CanFillForms`. Descriptive document information remains visible. Raw XMP packets require extraction permission unless the actual metadata stream uses Identity. An explicit stream filter takes precedence over EncryptMetadata. Only the catalog packet receives an implicit exemption. Original source and revision streams contain the bytes as stored, including their original protection.

### Encrypted updates

Tests use [the PDF 1.7 access table](https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/PDF32000_2008.pdf#page=69) and the [PDF 2.0 corrections](https://pdf-issues.pdfa.org/32000-2-2020/clause07.html). See [operation tests](../tools/PdfCheck/test_protected_access.py) for independent MuPDF controls for R2 through R6. Opening, search, copy, assistive extraction, display, printing, amendment and original byte access are distinct operations. These checks are behaviour of the reader and its clients. They cannot prevent capture of a displayed page or control another implementation.

[ISO/TS 32003](https://pdfa.org/resource/iso-ts-32003-aes-gcm/) adds V=6, R=7 and AESV4 in PDF 2.0. The reader verifies each string and stream with the [platform AES-GCM implementation](https://learn.microsoft.com/en-us/dotnet/api/system.security.cryptography.aesgcm?view=net-10.0). Validation checks the declaration, required filter and nonce reuse among the authenticated values encountered under a given key. Following [NIST SP 800-38D](https://csrc.nist.gov/pubs/sp/800/38/d/final), the incremental writer generates a fresh 96-bit random nonce per new value, including unchanged strings copied to a replacement dictionary. The local duplicate check does not inventory unreachable, historical or externally stored data. Independent [AEAD tests](../tools/PdfCheck/test_gcm.py) check ciphertext, empty strings, metadata and corruption of each authenticated component.

### Recipient lists and authenticated revisions

Supply the recipient's certificate and private key explicitly. The reader matches issuer and serial number or subject key identifier and checks the applicable key usage. Each crypt filter uses its own [CMS envelope](https://www.rfc-editor.org/rfc/rfc5652.html). RSA key transport and [ephemeral ECDH](https://www.rfc-editor.org/rfc/rfc5753.html) are supported, including the P-256, P-384 and P-521 curves. The latter uses a separate key wrapping step, with [AES](https://www.rfc-editor.org/rfc/rfc3394.html) or a [legacy wrapper](https://www.rfc-editor.org/rfc/rfc3217.html). The effective rights of a page intersect the matching grants for its default streams and strings. Embedded file filters can make extraction more restrictive. A matching decryption key gives no assurance about the trustworthiness of a sender. The [OpenSSL comparison](../tools/PdfCheck/recipient_compare.py) verified the permission word and a known red pixel in all 32 cases with OpenSSL 3.5.4.

`document.DocumentIntegrity` reports a verified [ISO/TS 32004](https://www.iso.org/standard/45877.html) message authentication code. A null result on a successfully opened document means no such assurance. Inspect `Location`, `DigestAlgorithm`, `Required` and `RevisionsVerified`. When permission bit 13 is clear, the reader checks every saved revision, subject to a 512 MiB cumulative limit on prior prefixes. An optional MAC checks only the current revision. A required missing MAC, broken token or uncertain required history prevents normal opening. The validation API reports the finding separately. The MAC authenticates the file with a key derived using [HKDF](https://www.rfc-editor.org/rfc/rfc5869.html). It cannot distinguish users who share the encryption key. The reader checks the actual byte gap, key wrapping, authenticated attributes and [algorithm protection](https://www.rfc-editor.org/rfc/rfc6211.html) when present. A token on a signature also binds the signature octets. Certificate identity, trust and changes to a signed revision require separate checks.

[Independent controls](../tools/PdfCheck/mac_compare.py) use [pyHanko](https://docs.pyhanko.eu/en/latest/api-docs/pyhanko.pdf_utils.crypt.html) 0.38.2 in an isolated Python environment. Run `python -B tools/PdfCheck/mac_compare.py --out artifacts/pdf/mac-compare.json` after building PdfCheck. In the four combinations of AES-CBC or AES-GCM with tables or cross-reference streams, the MAC matched on the original, a separately signed revision and two successive FreeSlate page rotation updates. The signature integrity check passed on each signed branch. The independently signed examples omit an object number in their combined cross-reference sections (7 for tables, 8 for streams), which still raises `XrefGap`. The [negative tests](../tools/PdfCheck/test_pdf_mac.py) also modify an earlier save and issue a valid new MAC to isolate the history check.

### Print copies

`document.WritePrintCopy(output)` from `FreeSlate.Skia` checks `CanPrint` before writing. Both quality modes select the Print usage event for each page, so print-specific layer visibility and annotation flags apply. The previous visibility state is restored after each read. High-quality printing uses page scenes. For restricted printing FreeSlate rasterizes at 144 dpi, with a limit of 40 million pixels per page and 128 MiB of accumulated encoded images. The resolution is a FreeSlate policy choice. The result is a separate, unprotected print file. Keep temporary copies private. A printer driver or external PDF viewer can apply further settings. The viewer reopens the input and checks whether the source has changed before preparing a print copy. The CLI equivalent is `PdfCheck print-copy input.pdf output.pdf` and requires a new output path.

## Reading comments and print marks

Use `CommentThreads(1)` to obtain the stored discussions on page one. Each message identifies its original zero-based annotation index. Replies follow their parents, and group members are listed on the primary. A broken reference or cycle is marked on the thread. Opening a note on a reply or group member opens its primary discussion.

```csharp
foreach (var thread in pdf.CommentThreads(1))
{
    foreach (var comment in thread.Messages)
        Console.WriteLine($"{comment.Depth}  {comment.Author}  {comment.Content}");
}
pdf.SetAnnotationNote(1, 0, true);
var view = pdf.DisplayPage(1);
pdf.SetAnnotationNote(1, 0, null);
```

`PrinterMarks(1)` reports normal and alternate forms with their stored style and colourant names. Only the normal slot is used for print marks. Both inventory queries require permission to copy. See the [checks, sample counts and limits](pdf-annotation-results.md).

## Local actions, media and print preview

The reader leaves actions inactive when opening, inspecting and validating a file. The interactive viewer starts a local view session and dispatches local actions at open, page changes, pointer and keyboard events. Applications can request an event explicitly. Pages start at 1. The annotation index starts at 0 in the page's original `Annots` array.

```cs
using var pdf = PdfDocument.Open("form.pdf");
var effect = pdf.ApplyLocalAction(page: 1, annotationIndex: 0);
if (effect.Destination is { } target)
    Console.WriteLine($"Page {target.Page} ({target.Mode})");
var view = pdf.ReadPage(1);
```

* `ApplyLocalAction(1, null, "O")` requests a page event. `ApplyLocalDocumentAction("OpenAction")` requests the catalog action. The return value separates applied and blocked operations, reset field names and the final destination. Local GoTo, Named page jumps and article threads can return a destination. The desktop viewer moves to its page. The API also supplies fit coordinates where present.
* `Hide` updates the Hidden flag for specified annotations or named fields. Other flags such as NoView and Print still apply. `ResetForm` sets selected editable fields to their inherited defaults or clears missing values. This differs from undoing an edit with `ResetFieldValue`. `SetOCGState` observes radio groups unless the action requests otherwise.
* `Next` runs in depth-first order with limits of 64 nested actions, 1,024 visits and a separate work budget. Blocked subtrees are skipped. A thrown error restores the prior field, visibility and layer state. Scripts, remote navigation, submissions, user files and media players are never dispatched by this API.
* `CaptureActionState()` retains default selections and annotation visibility for the identical source bytes. Restore this state and the separate layer state before replaying typed values. The viewer checks the source SHA-256 digest when reapplying changes. `OpenSourceStream()` provides read-only access to the original input, including any bytes beyond the last revision boundary.

* With an explicit `IPdfActionHost`, `DispatchAction`, `DispatchDocumentAction` and `CreateViewEvents` offer non-local actions to the caller. `Allow` sees the event and action identity. Only an authorised, supported request reaches `Handle`. Named initialisers receive their own checks. A rendition's program requires separate approval. The built-in reader provides no program interpreter and performs no file access or submissions on the document's behalf.
* Use `CreateViewEvents().Show(current,visible)` when the selected page or visible spread changes and `Close()` on exit. The result lists actions and pending destinations. In the native viewer **F11** starts a full-screen presentation. Use the arrow keys, space or the mouse buttons to navigate, and **Escape** to exit. Applications can use `StartPresentation`, `Step`, `GoTo`, `Elapse` and `Dispose` to control a show. Advance the clock after the transition has completed. See the [interaction results](pdf-interaction-results.md).

The **Medien** tab lists embedded assets and their available configurations. **Medium öffnen** presents a local player or a 3D view after user selection. Drag the model to rotate it, use the wheel to zoom, or choose a saved view and toggle specific parts. **Ton als WAV speichern** creates a new PCM file on explicit request. Both indices in `ReadMediaAsset(index, asset)` are zero-based. Only use a caller-chosen output path. Raw assets may contain active or malicious content.

[Local playback and 3D results](pdf-media-results.md) describe supported formats, privacy boundaries and comparisons. `ReadAudio` decodes packed samples, G.711 and supported local sound containers. `ReadSoundWave` returns signed 16-bit WAVE, with up to 32 channels, a rate up to 768 kHz and up to 33,554,432 source samples. An unknown CO codec requires another decoder. `MediaCandidates` keeps preference order, `SelectMedia` probes accepted sources, and `OpenMedia` exposes a stopped playback clock. Host-controlled actions and activation are explicit. `OpenArtwork` provides 3D navigation and rendering for embedded U3D and PRC. `OpenRichMedia` retains configurations, view snapshots and instance-specific state. The local player does not open external files or activate document-supplied scripts.

```sh
dotnet run --no-build -c Release --project tools/PdfCheck -- inspect form.pdf 1 --activate 1 0
dotnet run --no-build -c Release --project tools/PdfCheck -- inspect form.pdf 1 --event 1 page O
dotnet run --no-build -c Release --project tools/PdfCheck -- extract-media audio.pdf 0 0 recording.wav --wave
dotnet run --no-build -c Release --project tools/PdfCheck -- halftone artwork.pdf 1 GS1 300 proof.png
```

The halftone preview uses the named ExtGState's explicit HT definition. The CLI screens a composite grayscale rendering. `ScreenHalftone` accepts a caller-provided 16-bit plane, from 0 for black to 65535 for white. It returns one byte per pixel, either 0 or 255. Supported screens include types 1, 5, 6, 10 and 16, named or custom spot functions and transfer functions. The PDF 2.0 spot name list selects the first supported entry. An unknown list falls back to the device default. For individual inks use `RenderPlate` or `RenderPlates`. The [print checks](pdf-graphics-results.md#device-coverage-and-separation-simulation) describe `--scan` for pixel coverage, `SimulateSeparations` for a local display preview and `PdfCheck simulate` for a PNG proof.

## Verifying a certificate path offline

```sh
dotnet run --no-build -c Release --project tools/PdfCheck -- trust signed.pdf --root root.pem --intermediate issuing-ca.pem --at 2026-12-17T00:00:00Z --crl issuing-ca.crl --crl root.crl
```

Supply at least one independently trusted self-issued CA certificate. Repeat `--root`, `--intermediate`, `--crl` and `--ocsp` for additional DER or PEM inputs. The API `VerifySignatureChains` accepts a `PdfSignaturePolicy` with expected TSA and certificate policy identifiers, nonce, clock skew and accuracy limits. A missing `--at` selects current UTC. No trust anchor is taken from the PDF.

Inspect `Signature.Integrity`, `Chain`, `PolicyStatus`, `TimestampPolicyStatus`, `Revocation` and byte coverage independently. Without status inputs revocation is `NotChecked`. Incomplete status evidence can produce `Unknown`. Exit codes are 0 for successful requested checks, 1 for an invalid result or rejected policy, 2 for input errors and 3 for missing signatures or incomplete checks. No external revocation or issuer service is contacted.

```powershell
dotnet run --no-build -c Release --project tools/PdfCheck -- changes signed.pdf
dotnet run --no-build -c Release --project tools/PdfCheck -- trust signed.pdf --root root.pem --at 2026-12-17T07:00:00Z --archive true
```

Use `--embedded-evidence true` to include untrusted DSS, VRI and embedded revocation inputs. `--archive true` also verifies document timestamp renewals. Supply `--usage-rights-signer` with a separately approved certificate SHA-256 fingerprint to recognize rights from an authorized UR issuer. Such rights do not override the security handler.

`CheckSignatureChanges` compares consecutive verified saves. Its result lists each change and the original transforms that prohibit it. The CLI returns 1 for forbidden changes and 3 for inconclusive comparisons. An unsigned document reports `Unsigned`. `SignatureRestrictions` and `CanFillField` preserve earlier locks for editing. See the [signature measurements, supported profiles and limits](pdf-signature-results.md).

### Applying an explicit signature policy

For `ETSI.CAdES.detached`, inspect `Signatures[i].Pades`. The PAdES findings cover profile-specific requirements, including the distinction between a content timestamp and a signature timestamp. An explicit signature policy is separate from certificate policy OIDs, timestamp policy OIDs and workflow seed values. A PDF cannot approve its own policy.

For a policy whose entire rule set fits the local options, add `--pades-policy path-to-reviewed-rules.json` to the trust command. The UTF-8 JSON object requires `Id` (policy OID), `DigestAlgorithm`, `DigestHex` (expected policy hash for the specified version), `Signers` (array of allowed signer certificate SHA-256 fingerprints) and `Digests` (allowed signature digest names such as `SHA256`). Optional fields are `Commitments` (allowed OIDs), `RequireRevocation` (default true), `RequireContentTimestamp` and `RequireSignatureTimestamp` (both default false). A file containing unrecognized or duplicate properties is rejected. Policy and commitment qualifiers cannot be approved by this option. Repeat the option for additional policy OIDs.

For more complex policies, supply an independently reviewed evaluator in `PdfSignaturePolicy.PadesPolicies`. Use the policy specification's hash input. Never populate the expected hash from the document being verified. If the evaluator cannot assess all applicable requirements, leave that policy unconfigured. See [profile checks and limitations](pdf-signature-results.md#detached-pdf-20-signatures).

## Reading the document

### Coordinates, file specifications and extensions

```cs
var map = doc.PageCoordinates(1, dpi: 144);
var pixel = map.ToDevice(10, 20);
var user = map.ToUser(pixel.X, pixel.Y);
bool usesTransparency = doc.PageUsesTransparency(1);
var requests = doc.ResolveFragment("#page=1&zoom=125,10,20&highlight=20,80,40,60");

foreach (var spec in doc.EnumerateFileSpecifications())
{
    Console.WriteLine($"{spec.ObjectNumber} {spec.UnicodeName}");
    if (spec.Path is { } path)
        Console.WriteLine(Convert.ToHexString(path.ToPlatformBytes(PdfPathPlatform.Unix)));
}
foreach (var entry in doc.DeveloperExtensions)
    Console.WriteLine($"{entry.Prefix} {entry.Registration} {entry.BaseVersion} {entry.ExtensionLevel} {entry.KnownSpecification}");
```

`PageCoordinates` maps default page user space to continuous pixel coordinates measured from the top left of the visible page. It includes the media and crop intersection, page rotation and UserUnit. It excludes any additional transforms inside the page content or a viewer window.

`PageUsesTransparency` applies the PDF 2.0 Annex Q inspection method to stored PDF content. It follows selected resources, including nested forms, tiling patterns, image masks, all procedures of a Type 3 font used to draw text and all annotation appearance states. It considers optional content regardless of current layer visibility. This is a document property check. Visible pixels in one rendering can give a different answer. Inspection has limits on work, stream data and recursion. An exception during inspection is an indeterminate result. The method does not inspect a generated XFA layout or other files. For PDF 2.0, a non-Normal annotation blend mode can make the page use transparency even without a supplied appearance stream (EC3 #51). A catalog upgrade affects this decision.

`EnumerateFileSpecifications` visits typed indirect dictionaries in the active index, including compressed objects. For uses of simple strings and inline dictionaries as well, call `EnumerateFileReferences()` or `FileReferenceHistory(password, certificate)`. These retain the referencing role, page when known, owner, path and original byte spelling. `FileNameBytes` preserves F separately from the decoded UF name. `Path` uses the decoded UF name in UTF-8 bytes when available. `LegacyPath` uses F only. Named file systems such as URL have neither generic path. `FindEmbeddingCandidates("F", bytes)` returns matching unembedded typed specifications under the same key and file system. For UF supply the PDF string bytes including their original encoding. A match does not establish that the resources are identical. `PdfFilePath.Parse` expects bytes after PDF string decoding. Its `ResolveAgainst` overloads handle a containing file path or a hierarchical URL. Neither performs I/O. Treat all derived paths and URLs as untrusted input. For edition-specific URL spelling, use `ResolveUrlText(baseUri, "1.7")` or `"2.0"`. Use `FromComponents`, `FromPlatformBytes` and `ToSpecificationBytes` for byte-preserving path conversion. For an attachment with a Mac resource fork, `ReadAttachmentResourceFork(attachment.Index)` returns the decoded fork separately from the main stream.

`DeveloperExtensions` exposes direct catalog declarations including arrays and revision strings. `Registration` checks the offline prefix list. `MatchesKnownDeclaration` compares the supplied fields with the known ISO technical specification. The [edition report](pdf-edition-results.md) separately records actual operations, failures, deprecations and candidate developer names. No documentation URL is fetched.

`document.VersionCompatibility` describes the header and catalog declarations. The reader attempts to open future versions and the viewer warns if the declared version or document requirements are unsupported. Editing an unsupported version through an incremental save is disabled. A successful read does not establish that all features of a newer file have been processed.

Call `document.BeginCompatibilityReading()` to show one opening notice and one first-error notice for an unfamiliar PDF version or unmet requirements. Each `ReadPage` reports whether a feature was skipped. A missing result denotes an unavailable page. Access refusals, malformed streams, cancellation and unrelated failures still propagate. The viewer marks partial pages, continues to later readable pages and disables printing and export for an incomplete view. [The Annex I controls](pdf-annex-review.md#examples-versions-templates-and-comparison) also cover version checks for reference pages and FDF transfers.

### Opening a PDF at a fragment

For a local path, pass the fragment separately. This preserves literal number signs in file names. The viewer processes the document's own opening action first. It then applies the supplied page, named destination, structure identifier, comment, search and view parameters in order. Relative zoom and null view coordinates inherit the preceding view. No intermediate scroll competes with the final destination.

```powershell
FreeSlate.Viewer.exe 'report.pdf' --pdf-fragment '#page=2&zoom=125,15,30&highlight=15,90,30,44'
```

The native and browser viewers draw temporary highlights. Opening a different file clears them. A malformed fragment leaves the document's initial view in place. Unknown parameters and attempts at automatic file access produce a notice. Opening a file this way does not authorize file imports or attachment execution.

`ResolveFragment` accepts the fragment portion of a PDF URI and returns ordered Annex O requests. Percent escapes are decoded after splitting parameters. A comment requires a preceding page selection. A structure identifier uses the first content item and falls back to page one. Search selects the earliest case-insensitive whole word among the quoted words. Its UTF-16 offsets address `Text(page)`. View coordinates and zoom percentages retain their original units in the arguments. `Target` and `Highlight` give displayed page positions in points. Zoom offsets, view rectangles and highlights use a top-left origin. An explicit view uses the destination mapping of its page, including rotation.

`TextAreas(page,start,length)` returns clipped layout cells of the selected range. A character code producing several Unicode units has one cell. Reversal and replacement text keep the positions of the original glyphs. Substituted text can have no corresponding marks. A selection covers advance cells approximated by a one-em line, so it can include white space or omit an overhanging glyph. It is independent of the exact ink outline. The desktop fragment overlay accepts up to 4,096 search cells and limits view zoom to 5–6,400 percent.

An `ef` request matches the binary EmbeddedFiles tree key, returns an attachment index when found and leaves the remaining parameters in `EmbeddedFragment`. To authorize one local opening, call `OpenFragmentAttachment(fragment,out var steps)`. Dispose the returned document. A later `ef` needs a separate decision. The collection size, depth and access constraints apply.

An `fdf` request retains `FormDataUri` with `Resolved` false during inspection. Pass `PdfFragmentInput` values to `ApplyFragment` for explicitly authorized imports. Matching is ordinal on the decoded URI. The caller supplies bytes and chooses FDF or XFDF. The library snapshots the fields before the first import and rolls back on a later failure. Multiple imports are charged against the byte limit even when they use the same name. The library performs no implicit fetch, resolution against the filesystem, or script execution. Invalid recognized arguments can raise `FormatException`.

```csharp
var supplied = new PdfFragmentInput("data.xfdf", bytes, Xfdf: true);
var steps = pdf.ApplyFragment("#page=1&fdf=data.xfdf", [supplied]);
```

[Fragment tests](../tools/PdfCheck/test_fragment_actions.py), [text range tests](../tools/PdfCheck/test_text_areas.py), [native viewer checks](../tools/PdfViewerCheck/OpeningFragments.cs) and [browser checks](../tools/PdfCheck/viewer_web_check.py) cover page scaling, parameter ordering, physical selection, guarded imports and clearing a previous selection.



The same inspections are available from PdfCheck.

```powershell
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll coordinates sample.pdf 1 144 10 20
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll transparency sample.pdf 1
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll fragment sample.pdf '#page=1&zoom=125,10,20'
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll file-specs sample.pdf
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll file-specs sample.pdf --candidates F 646174612E637376
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll file-path 2E2E2F612E706466 --base 2F612F622F632E706466
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll inspect sample.pdf 1
```

### Metadata and content

* For a tagged non-interactive form, open **PDF-Optionen → Druckfelder**. Select a page to read labels, control types, selection states and printed values in structure order. **Zur Seite** opens the page. These entries are read-only. With assistive permission, use `PdfDocument.PrintFieldPages` for the one-based page numbers and `AccessibilityContent(page).PrintFields` for each control's name, value and UTF-16 range. `PdfCheck inspect file.pdf --assistive` includes the same information. See [structure checks](pdf-structure-results.md).

* `DocumentInfo` exposes the Info dictionary's text values. `DocumentInfoLanguages("Title")` gives explicit language ranges in the decoded Info title, with zero-based UTF-16 offsets after removing language escapes. The effective PDF edition determines whether a UTF-8 signature is recognized. Ill-formed Unicode can display replacement characters while the validator reports encoding errors for checked fields.
* `MetadataProperties` includes simple XMP values, RDF arrays, resources and language tags. Use `XmpValue(namespaceUri, property, language)` for localized properties. `Created` and `Modified` preserve the available date precision and time zone information. `OffsetMinutes` is null for an omitted offset. `EffectiveOffsetMinutes` applies the PDF default of zero and leaves an unknown XMP zone unset. Document and page metadata diagnostics cover selected syntax and representation rules. Complete schema validation remains open.

```cs
Console.WriteLine(doc.PageInfo(1).Label);
Console.WriteLine(doc.LogicalText(1));
foreach (var layer in doc.Layers)
    if (!layer.Locked && layer.Name == "Dimensions")
        doc.SetLayerVisible(layer.Index, true);

foreach (var file in doc.Attachments)
    Console.WriteLine($"{file.Name} ({file.MediaType})");
```

* `PageInfo` reports page boxes as lower-left and upper-right coordinates, plus rotation, scale, presentation duration and transition name. `PageLabel` handles numeric, alphabetic, Roman, prefix-only and empty labels. The API counts pages from one. The PageLabels number tree uses zero-based starting indices. Layer changes affect subsequent page reads. Layer, attachment and XFA packet indices start at zero.
* `ConfigureLayers(config: 0, usage: "View", zoom: 1.5, language: "de")` applies a selected configuration and usage rules. `ReadPageForUsage(1, "Print")` and `ReadPageForUsage(1, "Export")` apply the usage for one read and restore the active view. The viewer's static copies preserve the current view.
* `NamedDestinations` and `PdfBookmark.Destination` expose fit modes, coordinates and zoom. Viewer and HTML links navigate by page. `OpenAction`, `DocumentActions` and `PageActions(n)` describe recognized actions without running them. `ViewerPreferences`, `PageTransition(n)` and `Articles` report display and print settings, transition parameters and reading threads.
* `ReadPage` keeps the physical glyph list. Its `Text` accounts for replacement text and suppresses consecutive identical characters painted at the same origin. `MarkedContent` exposes page MCIDs. `LogicalText` walks the tagged structure in declared order, including content references within form streams. When no tagged content is found for the page it falls back to content order. Poor tagging can give incomplete results.
* [Metadata sources and revisions](pdf-metadata-results.md) describe the XMP graph, per-resource streams, Info comparisons, change events and page-piece equality. Use `WriteMetadataRevision` to save a `PdfMetadataEdit` to an empty destination.
* `Bookmarks`, `Fields`, `Structure`, `Layers`, `Metadata`, `Media`, `Attachments`, `XfaPackets` and `XfaValues` allow inspection. Accessing secondary trees may read additional objects and can fail independently of a page. Raw XML, `ReadAttachment(index)` and `ReadXfaPacket(index)` can contain sensitive or active content. Do not treat stored filenames as trusted paths. Recognized password fields are omitted from value projections.
* `LayerPanel(1)` reports the author's nested layer order and groups for the visible page. Both [viewer backends](pdf-graphics-results.md#optional-content-and-the-viewport) use the set of visible pages in the current layout, including left and right covers and right-to-left spreads. With `ListMode /VisiblePages`, the scan follows page operators into forms, patterns, soft masks, selected Type 3 glyphs and annotation appearances. It includes references inside hidden content. On a scan failure the reader warns and shows the full author list. `CaptureLayerState()` and `RestoreLayerState(state)` transfer a selection between opens of the same revision. After a user explicitly activates a link, `ActivateLayerLink(page, annotationIndex)` handles local SetOCGState actions only. The annotation index starts at zero.
* `LogicalText(1, expandAbbreviations: true)` expands tagged abbreviations. `StructureNamespaces`, `StructureParents`, `StructureParent(key, mcid)`, `StructureElementAtObject(number)` and `StructureElementById(bytes)` expose the declared logical structure independently of visual layout.
* `AssociatedFiles` records file associations and `Collection` describes a portfolio. For a named property source, `Range` identifies the exact decoded operator, body and closing positions. Call `MarkedProperties(page)` to enumerate all actual property uses. To highlight one, pass its zero-based index to `MarkedScene(page,index)` or `PdfMarkedCoverage.Measure(pdf,page,index,dpi)`. See [measurements and limitations](pdf-attachment-results.md). `VerifyAttachment(index)` compares embedded data with a declared checksum when available. `PageThumbnail(1)` reads a stored preview independently of the page scene. `Requirements` lists declared capabilities and handler names without loading handler scripts.
* `OpenWithCertificate(path, certificate)` takes an explicitly supplied recipient with a supported RSA or ECDH private key. The importer supports selected Adobe.PubSec envelopes and separate keys for crypt filters. No certificate discovery or key storage is involved.
* `SetAnnotationAppearance(1, 0, PdfAppearanceMode.Rollover)` previews the first annotation on page one. Normal, Rollover and Down are explicit view states. Print and Export usage select Normal. Call `ResetAnnotationAppearances()` to clear the preview. No action runs and the field value stays unchanged.
* `Signatures` checks the covered byte ranges of supported single-signer DER CMS signatures. `Integrity` can be Match, Mismatch, Unsupported, Malformed, InvalidByteRange or Limit. A match concerns only the covered bytes and the enclosed key. Check `CoversCurrentFile` and the nullable `CoveredRevision` separately. `Coverage` distinguishes CurrentRevision, EarlierRevision, UnverifiedFile, UnverifiedPrefix and Unavailable. A detached prefix can have matching CMS integrity without belonging to the active revision chain. Incremental updates may follow a signed revision. Certificate trust, revocation, authorized modifications, qualified status and full PAdES validation require separate verification.
* For `ETSI.RFC3161`, inspect `ImprintMatches` and `ImprintAlgorithm`. An imprint can use a different digest from the enclosing CMS. `SignatureTimestamps` contains independent checks over the signature octets. `TimestampUtc` and `TimestampPolicy` are claims. `VerifySignatureHistory` checks the historical evidence using an explicit trust policy.
* The reader checks supported signing certificate identifiers and [CMSAlgorithmProtection](https://www.rfc-editor.org/rfc/rfc6211) attributes. `DocumentSecurityStore` lists validation material with revision and object identities. `LegalAttestation` compares the author's declared counts with the selected save.

### Tables

`FindTables` puts the texts of the pages in rows and columns and finds the tables among them, with lines round their cells or
without. It goes by where texts and lines stand, needs no tags, and joins a table that goes on over several pages. Queries
in workbooks use it for `Pdf.Tables`.

```cs
foreach (var table in doc.FindTables(new() { FirstPage = 2, LastPage = 5 }).Where(t => !t.IsPage))
    foreach (var row in table.Rows)
        Console.WriteLine(string.Join(" | ", row));
```

* For each page there is one with all of its texts (`IsPage`, `Page002`) and then those of its tables (`Table001`), whose `Name` tells their pages. A cell between lines that holds nothing is an empty text; null stands where nothing is.
* The rules were measured with Excel, which finds the same in 561 of 599 files made for that and, table by table, in most documents of Word, Excel and other programs. Pictures are written as `[image]`, raised and lowered letters as `^{1}` and `_{2}`. Text in pictures is not read.

## Implementation and sources

* [PDF specification archive](https://pdfa.org/resource/pdf-specification-archive/) including [Adobe's copy of PDF 1.7](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf), [ISO 32000-2:2020](https://pdfa.org/sponsored-standards/) and [approved errata](https://pdf-issues.pdfa.org/32000-2-2020/).
* [Feature and operator catalog](../catalog/features/pdf.json). Entries describe the scope of each implementation. Some feature groups span several editions. A version marks a starting point for the group. The implementation is not certified for any PDF profile.
* [Object and key index](../catalog/format/pdf/objects.tsv) derived from [Arlington](https://github.com/pdf-association/arlington-pdf-model), XML grammar 0.6.0 for PDF 2.0, Git blob d7167e224f1cc9f0feee13272fa12c6db3491b5c. This is a reduced index of 613 definitions and 3,983 entries, including arrays and wildcard keys. It retains version, type and selected requirements. It omits possible values, links and special-case predicates. See the [Arlington license](../catalog/format/pdf/Arlington-LICENSE.txt). Listing a key says nothing about runtime support. The XML snapshot can lag newer TSV releases.
* [PDF Association examples](https://github.com/pdf-association/pdf20examples) exercise features including a prefix before the header, incremental updates, optional content and UTF-8. Downloads stay in the ignored specification folder. [Sources and SHA-256 values](../catalog/format/pdf/sources.json) pin the data. PDF 2.0 itself is distributed through the publisher's registration process.

The PDF source is under [src/FreeSlate/Pdf](../src/FreeSlate/Pdf). Syntax, cross-references, filters and object decryption precede interpretation. Names are decoded separately from byte strings. Object streams are decrypted once. A page's graphics state and Form scopes produce [VectorCanvas](../src/FreeSlate/Rendering/VectorCanvas.cs) data shared with [VectorDrawing](../src/FreeSlate.Skia/VectorDrawing.cs). No runtime PDF SDK or external rendering process is used. The existing HarfBuzz path supplies glyph outlines. Plain JPEG data can pass through to the backend. PDF-specific channel transformations and masks use the built-in DCT decoder. The renderers share the image, color, shading and annotation implementations. Test renderers are separate programs.

Form handling draws on the [XFA 3.3 specification](https://pdfa.org/norm-refs/XFA-3_3.pdf). Document timestamps use [RFC 3161](https://www.rfc-editor.org/rfc/rfc3161), [RFC 5816](https://www.rfc-editor.org/rfc/rfc5816) and [RFC 5035](https://www.rfc-editor.org/rfc/rfc5035). Signature algorithms use [RFC 4055](https://www.rfc-editor.org/rfc/rfc4055) and [RFC 8017](https://www.rfc-editor.org/rfc/rfc8017). Additional references include [ITU T.81](https://www.itu.int/rec/T-REC-T.81), [T.88](https://www.itu.int/rec/T-REC-T.88), [T.800](https://www.itu.int/rec/T-REC-T.800), [ICC specifications](https://www.color.org/icc_specs2.xalter) and [RFC 5652](https://www.rfc-editor.org/rfc/rfc5652). See [font data notices](../src/FreeSlate/Pdf/PdfFonts-NOTICE.txt) for glyph names, metrics and mappings. The [CMap generator](../tools/PdfCheck/generate_cmaps.py) records the source revisions for the 59 predefined mappings and four reverse character collections embedded in the engine.

## Reproducing the checks

Use .NET 10. The optional Python test environment uses Python 3.11+, Pillow with JPEG 2000 support, PyMuPDF and cryptography 45 or newer. The visual comparisons also use Poppler's pdftoppm. The full G.711 check uses FFmpeg. The Python dependencies and reference executables are only used by test tools.

```sh
dotnet build FreeSlate.slnx -c Release
dotnet build tools/PdfCheck -c Release
python -B tools/PdfCheck/evidence.py --oracles --jobs 3
python tools/PdfCheck/catalog.py --examples
dotnet run --no-build -c Release --project tools/PdfCheck -- validate input.pdf
dotnet run --no-build -c Release --project tools/PdfCheck -- history input.pdf --validate
dotnet run --no-build -c Release --project tools/PdfCheck -- extract-revision input.pdf 1 original-save.pdf
dotnet run --no-build -c Release --project tools/PdfCheck -- rotate input.pdf rotated.pdf 1 90 3 270
dotnet run --no-build -c Release --project tools/PdfCheck -- comments annotated.pdf 1
dotnet run --no-build -c Release --project tools/PdfCheck -- render annotated.pdf artifacts/pdf/notes 96 1 --note 1 0 open
dotnet run --no-build -c Release --project tools/PdfCheck -- render annotated.pdf artifacts/pdf/rollover 96 1 --appearance 1 0 Rollover
dotnet run --no-build -c Release --project tools/PdfCheck -- validate artifacts/fidelity/docx/generated
dotnet run --no-build -c Release --project tools/PdfCheck -- preview input.pdf preview.png
dotnet run --no-build -c Release --project tools/PdfCheck -- search input.pdf "total amount" --logical
dotnet run --no-build -c Release --project tools/PdfCheck -- inspect form.pdf 1 --set order.name Ada --xfdf-out data.xfdf
dotnet run --no-build -c Release --project tools/PdfCheck -- render form.pdf artifacts/pdf/forms 144 1 --xfdf-in data.xfdf --export
dotnet run --no-build -c Release --project tools/PdfCheck -- static-copy input.pdf visual.pdf --pdf20 --pages 3,1,3
dotnet run --no-build -c Release --project tools/PdfCheck -- render input.pdf artifacts/pdf/demo 96 1 --export --pdf20
dotnet run --no-build -c Release --project tools/PdfCheck -- render input.pdf artifacts/pdf/linked 96 --export --pdf20 --navigation
dotnet run --no-build -c Release --project tools/PdfCheck -- scan artifacts/fidelity/docx/generated --draw
python tools/PdfCheck/compare.py artifacts/fidelity/docx/generated --out artifacts/pdf/office --svg
python tools/PdfCheck/compare.py artifacts/fidelity/docx/external --sample 64 --out artifacts/pdf/external --svg
python tools/PdfCheck/compare.py spec/downloads/pdf/examples --out artifacts/pdf/pdf20check --svg
python tools/PdfCheck/roundtrip.py artifacts/fidelity/docx/generated --validate --version both
python tools/PdfCheck/roundtrip.py spec/downloads/pdf/examples --validate --version both --out artifacts/pdf/export-examples
python tools/PdfCheck/roundtrip.py artifacts/fidelity/docx/generated --validate --navigation --version both --out artifacts/pdf/export-linked
```

The optional `catalog.py --spec` downloads the publicly accessible PDF 1.7 reference and errata for offline study. The scanner deduplicates by SHA-256 and emits one JSON line per document. Without `--draw` it interprets all pages. With that flag it also draws a preview with a 256-pixel long edge. Preview success is independent of visual fidelity. The render command writes each selected page's JSON, SVG in HTML and PNG. `--export` also creates a static PDF. Choose an output directory separate from the input. Set `FREESLATE_PDF_PASSWORD` for the CLI's password input.

The comparison tool uses separate processes for each file and renderer, records failures and reports all three pairwise comparisons. Add `--dpi 96 150 300 600` for multiple resolutions or `--browser /path/to/chromium` for HTML screenshots. Open `index.html` in the output directory for the difference images. `scores.json` contains per-page metrics, feature warnings, first-page time, elapsed time and peak process memory. Image comparison uses the [existing Office metric](../tools/Fidelity/Compare/ImageCompare.cs), including the dominant background estimate, 40-level channel tolerance and one-pixel neighborhood. The page mean gives equal weight to small and large pages. SSIM uses grayscale windows. Text equality ignores whitespace and uses NFC. Origin errors use only pages whose ordered non-space glyph strings match exactly. Pure glyph outlines and blank pages do not provide text evidence.

Set `FREESLATE_PDF_ORACLES=1` for additional independent comparisons, including shadings and transparency groups. The optional lossless JPEG comparison uses FFmpeg. Use non-sensitive test data with command-line options. The preview command returns 3 if a leading-section preview is unavailable. The `inspect file.pdf [page]` subcommand prints the metadata, text projections, attachment hashes and signature results. Append `--layer 0 off` or `--config 0 --usage Print --zoom 2 --lang de` to test a different configuration. For recipient tests, `FREESLATE_PDF_CERT_PEM` and `FREESLATE_PDF_KEY_PEM` specify paths to a certificate and private key. Use temporary test credentials.

With `--navigation`, the round-trip checker uses MuPDF to compare the ordered titles and page numbers of local outlines and the internal link destinations on each page. It also checks for unexpected non-local output links. A source containing hidden or unresolved destinations may require manual review.

## Measurements on the local corpus

The table describes preview and rendering experiments. The independent [file diagnostics](pdf-conformance.md) now check additional version requirements and Unicode maps. An input may draw successfully and still have findings.

| Check | Observation |
|---|---|
| Unique PDFs from Word and Skia exports in the generated and external directories | 6,480 files, 14,665 pages drawn as previews, no exceptions, no reported warnings or undecodable pictures |
| Local specification documents and examples | 17 files, 9,742 pages drawn as previews. This set includes the seven PDF Association examples. Some documents need substitute fonts |
| Own Office corpus at 96 dpi | 58 PDFs, 122 pages. 99.831% mean ink match vs MuPDF, 93.296% vs Poppler. MuPDF vs Poppler 92.105% |
| Mean SSIM on the same pages | 0.99741 vs MuPDF, 0.96193 vs Poppler, 0.96338 between references |
| Text on these pages | 122 of 122 normalized page texts equal to MuPDF. 17,954 comparable glyphs had mean origin error 0.00060 pt |
| External Office sample at 96 dpi | 64 files, 72 pages. 98.096% vs MuPDF, 88.951% vs Poppler. MuPDF vs Poppler 87.840%. All 72 normalized texts matched MuPDF |
| PDF Association examples at 96 dpi | 7 files, 8 pages. 93.242% vs MuPDF, 78.273% vs Poppler, 76.492% between references |
| Large native presentation exports at 96 dpi | 3 files, 13 pages. 99.343% vs MuPDF, 99.235% vs Poppler, 99.805% between references. Normalized text matched MuPDF on all 13 pages |
| Static re-export of the 122 Office pages | 58 files, no page count or size check failures (0.02 pt tolerance). Original vs export, both rendered with MuPDF, 95.171% ink match. Both rendered with FreeSlate, 92.844% |
| Static re-export of the eight PDF Association pages | 7 files, no page count or size check failures. Original vs export, both rendered with MuPDF, 95.202% ink match. Both rendered with FreeSlate, 96.095% |
| Exported SVG rerasterized with MuPDF vs its own PDF output | 93.678% on the 122 Office pages, 92.373% on the 72 external pages and 92.548% on the eight PDF Association pages |

The evidence runner writes the per-feature test results to `artifacts/pdf/evidence.json`. The automated regression run covers syntax, graphics, fonts, forms, data extraction and bounded failure cases. The external sample contains the 64 smallest distinct SHA-256 values across 6,422 external files. The sample was selected after adjusting raster placement on the generated documents. The round-trip check renders both the original and the exported visual copy with MuPDF, then compares FreeSlate's own rendering before and after the round trip.

These measurements concern the stated files and render settings only. Preview success does not establish visual accuracy. The native renderer aligns horizontal glyphs to device baselines and quarter-, half- or whole-pixel horizontal positions according to size for raster output. Vector export and extracted origins retain their coordinates. Antialiasing and font substitution affect both reference renderers. The `--svg` check resolves the outer SVG dimensions to page points. It does not exercise browser layout or viewer interactions. Chromium did not start in the development sandbox. A separate Avalonia headless check covered the native viewer's options dialog, field validation, persistence on reload, reset, layers, bookmark jump, Ctrl+F, validation, revision selection, byte coverage and signature checks.

## Remaining limits

* The writers on this page (`WriteIncrementalCopy` and those for forms, notes, metadata, FDF markup, signatures (`WriteSignedCopy`) and validation data (`WriteValidationDataCopy`)) append one revision each. The open document stays as it was read, so the next change needs the saved file, and damaged files take no revision. An [editing session](pdf-editing.md) has neither limit. What it does not do yet stands [at its end](pdf-editing.md#what-is-missing).
* The [feature catalog](../catalog/features/pdf.json) records individual implementation boundaries. Neither a catalog entry nor a passing test establishes ISO conformance. The importer does not implement a PDF/A, PDF/X or PDF/UA validator.
* [Colour management and separations](pdf-graphics-results.md) include ICC v2 and v4 matrices, curves, lookup tables and supported multi-process elements. Source and destination transforms support embedded and caller-supplied profiles, with explicit intent selection and black point compensation. The multi-process path permits 32 stages, 16 intermediate channels, 16,384 curve segments and 64 MiB per supported profile. ICCmax and proprietary elements are outside the profile set. Unsupported profiles use alternate colours where possible. The RGB preview can estimate ink coverage. The plate device preserves native process and spot samples and handles overprint, calibration, per-object screening and local trap jobs. The results are digital separations. Physical press calibration needs a device profile and job settings.
* The renderer handles isolated and backdrop-dependent transparency groups, knockout, alpha-as-shape and text knockout. DeviceGray, CalGray and CalRGB groups include additive blending and CIE Y luminosity masks. CMYK, ICC and mixed ink groups, nested masks and SVG filter support can still affect the result. Overlapping tiling cells are composited within a repeat period, subject to a 4,096-cell overlap limit.
* Type 0 functions support all eight sample widths and interpolation orders 1 and 3. Type 4 interprets the PDF calculator operators with typed operands and a 256-entry stack. Both use bounded evaluation. The validator also checks definitions in unused resources.
* The flatness settings i and FL refine curves at the raster scale or at CSS pixel scale for SVG. A zero value and vector exports retain native curves. Stroke adjustment applies to selected rectilinear paths. Smoothness refines supported vector gradients. Curved strokes and complex shadings can differ by device.
* Complex gradients and meshes default to a 144 dpi target with about two million pixels per shading. Set `doc.ShadingDpi` before reading pages to request higher resolution. The CLI raises it automatically for high-DPI renders. The ceiling is approximately 16 million pixels per shading and 32 million per page. Coons and tensor patches use bounded tessellation. Large zoom factors can expose the approximation.
* Inline images recognize abbreviated keys in either order. The short form takes precedence. Binary image boundaries use the sample count, a supported length or the outer filter's terminator. The LZW reader tracks EarlyChange, resets and the end code, so a space-delimited EI inside a valid code stream is not mistaken for an operator. Damaged images may still require heuristic recovery.
* Image support includes CCITT, JBIG2 dictionaries and regions, sequential, progressive and predictive JPEG with Huffman or arithmetic coding, tolerance for 12-bit DCT and deferred heights, predictive samples with 2 to 16 bits and up to four components, and [JP2 and JPX still images](pdf-filter-results.md). JPEG diagnostics check marker structure separately from decoding. A file can be readable despite a precision mismatch. The reader also supports hierarchical JPEG with differential frames. The JPX reader selects among colour alternatives, supports signed palette columns up to 38 bits and uses the first baseline layer. Extended still compositions can register several codestreams. Unknown mandatory JBIG2 extensions, external JPX fragments and high-throughput JPEG 2000 are reported separately.
* Font processing checks selected CMap ranges, inherited writing modes, UTF-16BE destinations and character mapping lengths. TrueType glyph lookup includes post tables in formats 1, 2 and 2.5. Fonts include embedded TrueType, OpenType, Type 1, bare CFF, CID and Type 3 programs. Substitution, unusual encodings, missing Unicode maps, damaged subsets and some Type 3 device metrics can affect results.
* [Form diagnostics](pdf-field-validation-results.md) inspect field inheritance, widget relationships, choices, appearance grammar, rich text, calculation order, locks, signed seed constraints, XDP packets and local data descriptions. The Xfa report counts inspected markup and inactive content without listing field values. [XFA interaction and revisions](pdf-form-results.md#xfa-form-interaction-and-revision-results) cover repeated records, local prototypes, data-driven choices, qualified masters, overflow, columns, embedded images and software barcodes. The viewer identifies XFA forms and indicates deprecation in PDF 2.0. Template rendering uses empty pages or recognized placeholders and preserves populated pages. Unsupported expressions, scripts, external data and launch actions remain inactive. A redaction annotation does not remove underlying content. Embedded media retain a passive appearance before the user chooses playback. Model and codec limitations are recorded in the [multimedia results](pdf-media-results.md).
* Password processing and certificate encryption cover subsets of the security handlers. Password conversion distinguishes legacy PDFDocEncoding, revision 5 UTF-8 and revisions 6 and 7 SASLprep. The public-key reader uses RSA or ephemeral ECDH, per-filter recipient keys and selected envelope ciphers, including legacy RC2-CBC. Public-key permission byte order follows the effective edition, including a catalog version upgrade. OAEP needs matching digest and MGF1 hash and an empty label. See [signature algorithms and controls](pdf-signature-results.md) for the offline profile and legacy digest rules. PSS needs an ordinary RSA key, matching MGF1 hash, a salt as long as the digest and the standard trailer.
* The decoder limits input bytes, object depth, expansion, images, page operations, clipping, recursive forms and repeated mask work. Run untrusted data in a separate resource-limited worker. The default source limit is 256 MiB. The structure traversal budget scales from 250,000 to 750,000 visits with input size. The decoded stream limit is 128 MiB per stream with a 512 MiB cumulative budget for ordinary decodes and cached streaming output. Each image is limited to 40 million pixels. The general image path allows 100 million cumulative pixels per page including independent mask planes.
* Large 8-bit DeviceRGB and DeviceGray Flate XObjects starting at 262,144 pixels can be converted directly to PNG rows. A matching soft mask supplies alpha within the same row. The streaming path is bounded by 160 million pixel positions per page and 4 GiB of streamed samples per document. It retains compressed scene images. Non-default colour mapping, alternate decode arrays, mattes, different grids or interpolation settings use the general path. These limits can still leave a check incomplete. Large HTML scenes and native drawing can require considerable additional memory.

## Numeric function evaluation

Use `pdf.EvaluateFunction(objectNumber, rows)` on an authorized document to inspect numeric results before printing or rendering. Each input row is an independent call. For instance, for a one-input function at object 5, run `PdfCheck evaluate-function file.pdf 5` with `[[0],[0.25],[0.5],[1]]` on standard input. The output is a JSON array of numeric rows. The [function checks](pdf-graphics-results.md#numeric-function-checks) describe the supported forms and work limits.

## Apply pending redactions to a separate copy

This copy consists of pictures of the pages. `PdfEditSession.ApplyRedactions` [takes the content out of the file itself](pdf-editing.md#blacking-out) instead, and leaves the rest of the pages as text and drawings.

Choose **Dokument** and **Schwärzungen anwenden** in the PDF options. Review the marked areas, leave black replacement selected unless the document's own artwork is wanted, and save to a new name. The source remains sensitive. The output contains unencrypted page images and loses searchability, forms, annotations, attachments, signatures and metadata. Check all pages before sharing. Only the marked areas are removed. A [description of the checks and limits](pdf-annotation-results.md#applying-redactions) covers the separate replacement layer and conservative geometry.

The library entry point is `SkiaScene.WriteRedactedCopy`. The command below uses a new file, PDF 2.0 and 144 dpi. Omit `--pdf20` to emit PDF 1.7. The optional `--overlays` selects the authored replacement artwork.

```powershell
dotnet tools/PdfCheck/bin/Release/net10.0/PdfCheck.dll redact-copy marked.pdf removed.pdf --pdf20 --dpi 144
```
