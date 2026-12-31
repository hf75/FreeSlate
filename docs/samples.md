# Sample programs

FreeSlate is an engine; programs are built on it. The repository holds three small ones, to try the engine out and to see how
it is used. None of them is meant to stand in for PowerPoint, Word or Excel, each covers only a part of what the engine
can do, and none shows workbooks: [Working with workbooks](workbooks.md) has the calls a spreadsheet program needs.

- [Presenter](#presenter)
- [Viewer](#viewer)
- [Writing experiment](#writing-experiment)

## Presenter

```sh
dotnet run --project src/FreeSlate.Presenter -- deck.pptx
```

The presenter is a small [Avalonia](https://avaloniaui.net/) app that converts a presentation and shows it in the platform's
web view (WebView2 on Windows); *Präsentation starten* runs the slide show full screen (the presenter's interface is German
for now). It does not edit presentations. In Visual Studio, open `FreeSlate.slnx` rather than the presenter's project file,
so that the presenter always runs against the current engine.

## Viewer

```sh
dotnet run --project src/FreeSlate.Viewer -- report.docx
```

The viewer opens Word documents, presentations, [OpenDocument](opendocument.md) texts, presentations and drawings, and PDF
files (its interface is German too) and draws their pages with
Skia; *Browser* shows FreeSlate's HTML in the platform's web view instead. It zooms (automatic, page width, whole page,
50 to 200 %), jumps to a page, follows links (to bookmarks of the document or to the web), shows a document with its
markup, prints it, saves it as PDF (or PDF/A for archiving) or HTML, and loads it again when it is saved elsewhere (F5
does too). A document that cannot be converted shows the whole exception.

To try out the engine's editing, text of documents and slides can be changed where one clicks (the viewer is not meant as an
editor): typing, Backspace, Delete, Enter, Shift+Enter, selecting by
dragging, with Shift and the arrow keys or with Ctrl+A (the status bar names the paragraph and the place), Ctrl+B, I and U
for bold, italic and underline, Ctrl+C, X and V to copy, cut and paste text, Ctrl+Z and Ctrl+Y to undo and redo, Ctrl+S to
save. Only the pages a change touches are drawn again.

On Windows with Word installed, *Word daneben* puts Word's own pages beside FreeSlate's, *Word überblendet* lays them over
FreeSlate's with a slider between the two, and *Unterschiede* shows where the two differ: Word prints the document to PDF
through COM, as the fidelity tool renders its references, and Windows rasterizes the pages.

For PDF files, *PDF-Optionen* holds the outlines, layers and values of form fields, and Ctrl+F searches the text. Under
*Dokument* a saved revision can be checked or saved as an exact copy (earlier versions can expose deleted data), and *PDF
prüfen* runs diagnostics. Static copies are saved as PDF 1.7 or 2.0, *mit Lesezeichen und internen Links* with their local
navigation rebuilt. It can also write notes and changed form values into a new revision, apply redaction marks to a copy made of
pictures, open portfolios and play the media of a document. What programs can do beyond that, from moving pages to changing the
text on them, is shown in [Editing PDF files](pdf-editing.md).

## Writing experiment

```sh
dotnet run --project src/FreeSlate.Editor.Desktop
```

How else could an editor look that is built on this engine? The experiment (`src/FreeSlate.Editor`) is a sheet to write on,
without menus or ribbons. Text is given meanings and a tone instead of fonts and sizes, a paragraph is dragged along one
line from title to margin note, and what can be done with text, a picture or a table stands on a ring of signs that opens
where one works. Its documents are Word documents that look alike in Word. It opens on an empty sheet to type on at once; it
opens no files yet and has no command of its own for saving one.

It has its own window frame (the window keeps the platform's behaviour, Windows' snap layouts for instance), one light
theme, German and English. The window's buttons fade away while the pointer is elsewhere; one of them, or F11, goes to full
screen, where the top edge of the screen brings the buttons back and F11 or Escape leave. `--language en` overrides the
language for one run; otherwise it follows the system until the user chooses. Its themes and languages are resource
dictionaries (`Themes/`, `Localization/`), a new one is a copy with other values.

With an Anthropic API key in `ANTHROPIC_API_KEY`, Claude works at the ring: type a wish while the ring shows (or press
Ctrl+Space), and Claude writes into the document where the ring was opened, live, with nearly everything the engine can put
into a Word document (tables, charts Word can edit, SmartArt, formulas, vector graphics, notes, citations, forms), sets up the
pages, reviews with tracked changes and comments, changes pictures and the tone as the ring does, or answers on a card. What
Claude does not change stays; the ring's middle keeps or takes back what it did. Asked to save, it writes the document as
`.docx` into the folder `FreeSlate` in the user's own folder, with the fonts the computer lacks embedded. So far this works
with `dotnet run`: Anthropic's SDK serializes by reflection, which the ahead-of-time compiled build does not have.

Published, it is ahead-of-time compiled: `dotnet publish src/FreeSlate.Editor.Desktop -c
Release -r win-x64` gives a native program, `dotnet publish src/FreeSlate.Editor.Browser -c Release` a page (it needs
the workload `wasm-tools`; the solution leaves the browser's project out of its build for that reason). So far it has
run on Windows and in Chromium.
