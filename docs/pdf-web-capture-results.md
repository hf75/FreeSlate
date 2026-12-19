# Web Capture checks

FreeSlate inspects stored source information and processes supplied local bytes under ISO 32000-1 and ISO 32000-2, 14.10. Reading a PDF never dispatches a retrieval command, follows a redirect, starts a converter or opens an external stream. The conversion of arbitrary source files into PDFs remains with the importing application.

## Directory and recorded requests

`PdfDocument.WebCapture` preserves the history order, the initial page insertion order and the full set of sources, including the timestamps and URL alias chains. `ByUrl` and `ByIdentifier` can return more than one content set. `Parent` checks the object number too. A stored image set is counted by actual page content, including referenced forms and masks. Multiple uses on a page count once. `ImageSetsForPages` recounts a selection of one-based page numbers, including copies, and drops unused members and counts in parallel. This is a calculation on the directory. It does not edit the file.

`PdfCheck web-capture input.pdf --url http://example.test/a --pages 2,1,1` inspects the directory and the image sets for a selection. Use `--id HEX --object N` to disambiguate a parent by object membership. URLs may include sensitive query data. Header values and bodies are omitted from this output. `--hash-requests` adds SHA-256 digests of the local request bytes. The explicit document methods `CaptureHeaders` and `CapturePost` provide copies under the document extraction permissions.

## Keys and validation

The URL resolver uses [RFC 1808 section 4](https://www.rfc-editor.org/rfc/rfc1808.html#section-4) for PDF 1.7 and [RFC 3986 section 5.2](https://www.rfc-editor.org/rfc/rfc3986.html#section-5.2) for PDF 2.0. It keeps escaped path octets intact, separates URL fragments and handles the legacy parameter component. Host and path restrictions follow the command flags, including the table reference corrected by erratum 222.

`PdfCaptureIdentity` calculates the format's 16-byte MD5 identifiers from caller-supplied original bytes, including auxiliary identifiers in first-reference order for a non-PDF source. It also generates destination and field suffixes. The caller supplies the original text to calculate a text-only identifier. A stored digest cannot on its own establish the original bytes, retrieval date, or source authenticity.

The tests in `test_capture_keys.py` and `test_web_capture.py` compare independent byte calculations, all 256 identifier byte values, compressed POST data, default retrieval settings, aliases with implicit and explicit final addresses, and shared image counts. Negative cases include inconsistent keys, invalid URLs, missing members, multiple owners, direct parent pointers, reserved command bits, header endings, and settings referenced from outside the converter graph. File validation checks the recorded structure. It cannot establish the historical order or content of unrecorded events.
