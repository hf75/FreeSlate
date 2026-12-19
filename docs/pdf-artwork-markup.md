# 3D view comments and projection copies

## Working in the desktop viewer

Open the local model from **Medien** and choose a stored view. **Werkzeuge** shows the toolbar. **3D-Kommentare …** opens a copy editor for the current view. A camera moved by hand no longer identifies a preset. Select a saved camera or use **Zurücksetzen** to recover that association. Stop playback before starting an edit.

Choose **Neu anlegen** or select an existing entry. Enter the author and text. Page rectangles take four numbers in default page coordinates, ordered left, bottom, right, top. Lines drawn by the editor follow the rising diagonal of the rectangle. Existing line endpoints survive text edits.

For a PDF 2.0 projection, enter two world-space triples for the leader anchor and label. The initial suggestion uses a visible primitive when available. Choose the exact coordinates for the intended location. The label appears in the active model. An empty rectangle suppresses the additional page icon.

**Kopie speichern …** requires a new PDF filename. The application validates a single incremental revision before committing a staged file without replacement. The open document stays unchanged. To amend a copy, open that copy first. Other unsaved form, layer or display changes are excluded. Earlier revisions remain recoverable after a deletion.

## Library example

```csharp
using var document = PdfDocument.Open(path, password);
using var model = document.OpenArtwork(mediaIndex);
model.Activate();
model.SelectView(0);

var note = PdfArtworkMarkup.AtCurrentView(model, PdfArtworkMarkupKind.Text,
    new PdfPageRectangle(20, 20, 40, 40), author, text);
using var buffer = new MemoryStream();
var report = document.WriteArtworkMarkupCopy(buffer, note, password);
```

The save checks that this session still uses the stored camera. Supplying a view from `document.Artwork(mediaIndex).Views` to the record constructor also supports offline editing without activating or decoding geometry. The writer decodes the PDF stream for the optional change-detection checksum on new view comments. It leaves an existing checksum intact, so a later text edit cannot hide a replaced model.

```csharp
var current = document.Artwork(mediaIndex).Views[0];
var entries = document.ArtworkMarkups(mediaIndex, current);
var changed = entries[0] with { Contents = correctedText };
var removed = entries[0] with { Delete = true };
```

Submit one change per checked copy. Supply the original credential on encrypted files. The destination must be empty and writable. The source retains its encryption and revision history. The caller owns both streams.

## Scope of the implementation

- Sections 13.6.6 in both editions cover the association. The saved annotation addresses its parent and exact view by object identity. A reader also resolves a same-page annotation name. An inline camera can be promoted to an indirect object with the encoded 3D payload preserved.
- Text, Square, Circle and Line entries have fresh vector appearances. For PDF 2.0, sections 13.6.7.3.6 and 13.6.7.4 link a 3DC note to its Projection annotation in both directions. The paired revision updates the view measurement list without removing unrelated measurements. A zero-area projection omits its appearance in accordance with section 12.5.6.24.
- The editor supports same-page entries on ordinary 3D annotations in untagged fixed-page documents. The checked writer rejects inaccessible, ambiguous or protected changes. Changing a model view also requires document modification rights. A shared view cannot silently acquire a projection through one of several annotations.
- RichMedia owners, discussions requiring coordinated edits, custom markup styles and cross-page authoring remain outside this editor. Editing and rendering depend on separate capabilities. The desktop editor requires a locally presentable model.

`tools/PdfCheck/test_artwork_markup.py` contains 15 synthetic checks. These cover both editions, visual selection, model replacement, source bytes, encrypted permissions, retained measurements and refusal before output. `tools/PdfViewerCheck/ModelMarkup.cs` uses headless controls with a local test picker and reopens the resulting copies.
