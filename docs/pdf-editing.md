# Editing PDF files

FreeSlate changes PDF files: their pages, the text and the pictures on them, comments, links, bookmarks and form fields. It
blacks out, finds what a file hides, makes files smaller, recognizes the text of scanned pages and compares two versions of a
document. It is the engine for a program of your own and has no window. Call by call it does what the commands of a program
such as Adobe Acrobat do.

Reading, drawing, checking and signing PDF files is the subject of [PDF in FreeSlate](pdf.md), and
[From PDF to Word, Excel and PowerPoint](pdf-conversion.md) tells how they become documents, workbooks and presentations. The samples belong together:
each goes on with the `session` of the ones before.

- [Opening, undoing, saving](#opening-undoing-saving)
- [Pages](#pages)
- [Text on the page](#text-on-the-page)
- [Pictures and drawings](#pictures-and-drawings)
- [Layers](#layers)
- [Watermarks, headers and page numbers](#watermarks-headers-and-page-numbers)
- [Comments](#comments)
- [Links and bookmarks](#links-and-bookmarks)
- [Forms](#forms)
- [Blacking out](#blacking-out)
- [What a file hides](#what-a-file-hides)
- [Fields and comments as part of the page](#fields-and-comments-as-part-of-the-page)
- [Smaller files](#smaller-files)
- [Properties, opening and attachments](#properties-opening-and-attachments)
- [Text in scans](#text-in-scans)
- [Tags](#tags)
- [Files for archives](#files-for-archives)
- [Two versions compared](#two-versions-compared)
- [What a file allows](#what-a-file-allows)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Opening, undoing, saving

```csharp
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Skia;

using var session = PdfEditSession.Open("contract.pdf");            // or a stream, with a password or a certificate
session.DeletePages(3);
session.RotatePages([2], 90);
session.Undo();                                                      // and Redo; session.Steps names what can be undone
using (session.Group("Cover"))                                       // several changes that are one step
{
    session.InsertBlankPage(1);
    session.AddText(1, "Contract 2026/17", new PdfPoint(72, 120), new() { Size = 28, Bold = true });
}
File.WriteAllBytes("page-1.png", SkiaScene.Png(session.Document.ReadPage(1).Scene));
session.Save("contract-edited.pdf");
```

`session.Document` is the document as it stands now, to be drawn, read and searched like any other `PdfDocument`. Every step
makes a new one, so ask for it again after a change. Text, fonts and pictures keep the form they are stored in: nothing is
drawn anew, and nothing becomes an outline.

Pages count from 1 and have the numbers they have at the moment of the call. Places and lengths are in points (1/72 inch) from
the upper left corner of the page as it is shown, whatever its rotation. A step that fails, or that
`session.CancellationToken` cancels, leaves the document as it was.

Nothing is written before one of these calls:

| Call | What it writes |
|---|---|
| `Save(path, options)` | a complete new file. What was deleted or replaced is not in it, nor are earlier versions of the file. It can replace the file that was opened |
| `SaveRevision(path)` | the bytes of the file as it was opened, with all changes behind them. What was deleted can still be found in it |

A signed file always gets its changes appended, because a new file would break the signatures. A damaged file is put in order
when it is opened and saved as a sound one. The options of `Save` change the protection, pack the file and declare a higher
version of PDF:

```csharp
session.Save("protected.pdf", new() { Protection = PdfProtection.Password("open sesame") });
session.Save("smallest.pdf", PdfSaveOptions.Smallest);               // packed as small as it goes without any loss
```

`PdfProtection.None` takes a password away, `Passwords` sets one for opening and one for the owner with permissions for the
others, and `Recipients` encrypts for the holders of certificates. Changing the protection of a file needs its owner password.

## Pages

```csharp
session.MovePages([4, 5], 2);                                        // the first of them becomes page 2
session.DuplicatePages([1], 2);
session.CropPages([2], new PdfPageRectangle(36, 36, 559, 806));      // hides the rest and does not remove it
session.LabelPages(1, 2, PdfLabelStyle.LowerRoman);                  // i and ii in a reader

using var annex = PdfDocument.Open("annex.pdf");
session.InsertPages(session.PageCount + 1, annex);                   // or some of its pages, anywhere
session.ReplacePages(2, annex, [1]);

using var joined = PdfEditSession.CombineFiles("contract.pdf", "annex.pdf");
joined.Save("joined.pdf");
foreach (var part in joined.SplitByBookmarks())                      // or SplitByPages(10), SplitBySize(5_000_000)
{
    using var file = joined.ExtractPages(part.Pages);
    file.Save($"part-{part.First}.pdf");
}
```

Pages come along with their text, fonts and pictures as they are stored, with links, comments, form fields, layers, tags and
the bookmarks that lead to them. `PdfImportOptions` leaves out what is not wanted.

- Links and bookmarks to a page that is not there any more go. A bookmark with others below it stays as their heading.
- A field whose name the document has already gets another one, so that both keep their values.
- What is seen of a signature becomes a part of the page. It only vouches for the document it was made in.
- `ReplacePages` keeps the links, fields, bookmarks and comments of the old page and adds the comments of the new one.
- Every page keeps the label it had. Moving a page does not change the order in which the tags have the document read aloud.
- Joined and extracted files have no password. A joined file says nothing about its title or author, an extracted one the same
  as its source.
- A file that is taken over has to allow copying its content. Pages of dynamic XFA forms cannot be taken over.

## Text on the page

```csharp
int places = session.ReplaceText("2025", "2026");                    // everywhere, regardless of line breaks
session.ReplaceText(new Regex(@"(\d+) EUR"), "€ $1");

var title = session.Document.PageItems(3).OfType<PdfTextItem>().First();
session.ChangeText(title, "Agreement on the delivery of goods");
title = session.Document.PageItems(3).OfType<PdfTextItem>().First();
session.FormatText(title, new PdfTextLook { Size = 20, Color = 0x1f4e79 });

session.AddText(1, "This version replaces all earlier ones.",
    new PdfViewBox(72, 500, 300, 0), new() { Font = "Georgia", Size = 11 });   // lines break at the edge of the area
```

A PDF file knows no paragraphs, only letters at places. The engine finds the lines, paragraphs, columns and table cells they
form, or takes them from the tags of the document, and sets a changed paragraph anew within its place:

- Letters that stay keep their look and, as far as nothing before them has changed, their place. New ones are set in the font
  of the page if that has all of them and may be used for it, otherwise in one of the same family or kind.
- What `AddText` writes brings its font along, with only the letters it needs. Texts that are added later go on with it, so
  that a page can also be made of many small ones.
- The paragraph gets new lines where it needs them, and what stands below it in the same column moves. Where there is no room
  its letters become smaller, down to half their size. If that is not enough, the call throws and nothing changes.
- With `wrap: false` lines stay the lines they are and get as long as their text needs.
- Underlines, highlights, boxes, links and marks go along with their text. Text never flows into another column or page.
- Hebrew and Arabic are found and replaced in the order in which they are read.
- Text that is only there to be found, as over a scanned page, stays. The text of fields and comments has calls of its own.

`PageItems` gives the paragraphs with their lines, their looks (`Runs`) and their alignment. `ReplaceText` and `FormatText`
also take a range of the text of a page, as `Document.PageText(page)` finds it under a pointer.

## Pictures and drawings

```csharp
var logo = session.Document.PageItems(3).OfType<PdfPictureItem>().First();
File.WriteAllBytes("old-logo.png", session.Document.Picture(logo).Data);   // a JPEG as it is stored, others as PNG
session.ReplacePicture(logo, File.ReadAllBytes("logo.png"), everywhere: true);
session.AddPicture(1, File.ReadAllBytes("logo.png"),
    new PdfViewBox(400, 40, 120, 0), new() { Description = "Our logo" });  // the height follows from the width

var items = session.Document.PageItems(3);
session.MoveItems(0, 20, items[^1]);
var last = session.Document.PageItems(3)[^1];
session.PlaceItem(last, last.Area.Turned(90));                       // another place or size, turned or in a mirror
session.DeleteItems(session.Document.PageItems(3)[^1]);
session.BringToFront(session.Document.PageItems(3)[0]);              // or SendToBack, BringForward, SendBackward
```

`PageItems` lists everything a page draws in the order in which it does: paragraphs, pictures and drawings. What cannot be seen
is there as well and says why (`Hidden`). An item stays valid until its page changes.

- Pictures come as PNG, JPEG, GIF, BMP or TIFF, or as a page of a PDF file, whose text and lines stay what they are.
- A new picture fills the area of the old one and keeps its own proportions, unless `Stretch` says otherwise.
- `CropPicture` hides the edges of a picture. They stay in the file until `RemoveHiddenData` takes them out.
- `DescribePicture` says what a picture shows to those who cannot see it.
- Deleting something also takes away the links over it, what the tags say about it and what nothing else needs in the file.
- What is brought to the front or sent to the back keeps its place and its looks, and where it lies among the other things of
  the page is all that changes. One step forward or backward goes past the next thing that can be seen and lies over or under
  it. Several things at once keep their order among each other. The order in which a tagged document is read stays the same.

## Layers

```csharp
foreach (var layer in session.Document.Layers)
    Console.WriteLine($"{layer.Index}: {layer.Name} {(layer.Visible ? "shown" : "hidden")}");
session.RenameLayer(0, "Dimensions");
session.DeleteLayers(2);                                             // with everything on it
session.FlattenLayers([1]);                                          // or all of them
```

A layer that is merged into the page cannot be switched any more: what it shows on the screen at this moment stays as a part of
the page, and what it hides goes out of the file. `session.Document.SetLayerVisible` decides beforehand which it is. What is
seen only while a layer is off stays when this layer is deleted.

## Watermarks, headers and page numbers

```csharp
session.AddWatermark(new PdfWatermark { Text = "DRAFT", Angle = 45, Opacity = .3 });
session.AddBackground(new PdfPageBackground { Picture = File.ReadAllBytes("letterhead.pdf") }, 1);
session.AddHeaderFooter(new PdfHeaderFooter { HeaderRight = "{date:d MMMM yyyy}", FooterCenter = "{page} / {pages}" });
long next = session.AddBatesNumbers(new PdfBatesNumbers { Prefix = "ABC-", First = 1 });   // for the next document
session.RemovePageElements(PdfPageElements.Watermarks);
```

They can be left out of the print or of the screen, and they stand upright on turned pages. The content of the pages does not
move to make room for them. They are marked as what they are, so that nobody has them read aloud and `RemovePageElements` finds
them again, also those that other programs have made. A watermark hides nothing: what is below it stays in the file.

## Comments

```csharp
session.Author = "Reviewer";
session.MarkText("penalty");                                         // highlighted wherever it stands
var note = session.AddComment(1, new PdfNote(new PdfPoint(500, 80)) { Text = "Is this still right?" });
session.ReplyTo(note, "Yes, since May.");
session.SetCommentState(note, PdfCommentState.Accepted);
session.AddComment(1, new PdfStamp(new PdfViewBox(380, 60, 150, 50)) { Label = "Approved" });

var hit = session.Document.FindText("within 14 days").First();
session.SuggestText(hit.Page, new(hit.Start, hit.Length), "within 30 days");   // struck out, with the new text beside it
foreach (var comment in session.Document.Comments(1))
    Console.WriteLine($"{comment.Author}: {comment.Text}");
```

| Kind | What it is |
|---|---|
| `PdfTextMark` | highlighted, underlined, struck out or squiggly underlined text |
| `PdfNote` | a note with an icon |
| `PdfTextBox` | text on the page, with a line that points somewhere if wanted |
| `PdfInk`, `PdfLine`, `PdfShape`, `PdfPolygon` | freehand strokes, lines with arrows, rectangles, ellipses, polygons and clouds |
| `PdfStamp` | a stamp with a text of its own, a picture or a page of a PDF file |
| `PdfCaret` | the sign that something is to be inserted |
| `PdfFileComment` | a file attached to a place |
| `PdfRedactionMark` | an area that is to be [blacked out](#blacking-out) |

A comment that was read is changed with a `with` expression and `ChangeComment`; only what differs is written, so what other
programs have said about it stays. Deleting one also deletes the answers to it. A locked comment refuses changes until
`Locked = false`. `ImportComments` takes over the comments of an FDF file.

## Links and bookmarks

```csharp
session.LinkText("Annex A", new PdfPageTarget(4));                   // every place where it stands
session.LinkAddresses();                                             // web and mail addresses in the text
session.AddLink(1, new PdfLink([new PdfViewBox(72, 700, 120, 14)], new PdfWebTarget("https://example.org")));

session.AddBookmark(new PdfBookmark("Annex", 4, 0));                 // page 4, on the first level
session.AddBookmark(new PdfBookmark("Prices", 5, 1));                // below it
session.BookmarkHeadings();                                          // one for each heading of a document with tags
```

A target is a page or a place on it, an address, another file, or a command of the reader such as printing. Targets that run
a script can be read and written, but the engine never runs them. `SetBookmarks` gives the document a whole new list.

## Forms

```csharp
session.AddFields(1,
    new PdfTextField("name", new(150, 200, 250, 20)) { Description = "Your name", Required = true },
    new PdfTextField("net", new(150, 230, 100, 20)) { Scripts = PdfFieldScripts.Number(2) },
    new PdfTextField("tax", new(150, 260, 100, 20)) { Scripts = PdfFieldScripts.Number(2) },
    new PdfTextField("total", new(150, 290, 100, 20)) { ReadOnly = true, Scripts = PdfFieldScripts.Number(2).Sum("net", "tax") },
    new PdfComboBox("country", new(150, 320, 150, 20), [new("Austria", "AT"), new("Germany", "DE")]),
    new PdfCheckBox("agreed", new(150, 350, 14, 14)));
session.FillField("net", "100");
session.FillFields(new Dictionary<string, string> { ["tax"] = "19", ["country"] = "DE", ["agreed"] = "Yes" });
Console.WriteLine(session.Document.FormControls(1).OfType<PdfTextField>().First(f => f.Name == "total").Value);   // 119
```

There are text fields, check boxes, radio buttons, lists, push buttons and fields for signatures. Boxes with the same name
are places of one field and show one value. `ChangeField`, `RenameField`, `DeleteFields`, `SetTabOrder` and
`OrderCalculations` do the rest.

Filling in keeps the rules of a form: number formats, dates, limits and sums are carried out without running a script, as they
are the ones most forms are made of. Other scripts are left out, unless `session.FieldHandler` carries them out. A value that is
not allowed throws.

## Blacking out

```csharp
session.MarkText(PdfTextPatterns.Iban, new PdfRedactionMark([]) { Overlay = "removed" });   // to look at them first
int done = session.ApplyRedactions();
session.RedactText("Miller");                                        // or both at once
```

Nothing is left in the areas: letters, also invisible ones, the parts of lines and surfaces and the pixels of pictures are
taken out of the file and not only covered. So are the links, comments and fields that reach into them, and what the tags say in
place of the content.

- Marks that other programs have made are applied as well.
- How wide a gap is can still be seen, and may tell what stood there.
- Other pages, bookmarks, the title, attachments and the letters in embedded fonts are not touched.
  [What a file hides](#what-a-file-hides) takes care of most of them.
- The patterns find what looks like an account number, a mail address or a date. Look at the marks before you apply them.
- `Undo` brings everything back as long as the session lasts. The saved file has nothing of it, and `SaveRevision`, which would
  keep it, is refused.

## What a file hides

```csharp
foreach (var item in session.FindHiddenData())
    Console.WriteLine($"{item.Kind} on page {item.Page}: {item.Text}");
session.RemoveHiddenData(PdfHiddenData.All & ~PdfHiddenData.RecognizedText);   // scans can still be searched
```

`PdfHiddenData` names the kinds: properties, attachments, comments, scripts, hidden text, the recognized text of scans, what
other things cover, hidden layers, what lies beyond the edge of a page, hidden fields, and what programs and earlier versions
of the file have left behind. Every page looks afterwards as it did, on the screen and on paper.

Something counts as hidden if it is seen neither on the screen nor in print as long as nobody changes a reader's settings.
Bookmarks, links and visible fields are not hidden. Not looked at are very small text, the letters in embedded fonts, and what a
comment covers. Removing hidden fields can stop calculations that need them. A claim that the file is PDF/A or PDF/UA is
not checked again.

## Fields and comments as part of the page

```csharp
session.Flatten(new PdfFlattenOptions { Comments = false });         // the fields only
session.Flatten();
```

The pages look as before, but nothing can be filled in, moved or answered any more. The text of fields and text boxes can
still be found and selected. Of a note only its icon stays. `AsPrinted` takes what was printed instead of what was shown on the
screen. Links, films and redaction marks that have not been applied stay.

## Smaller files

```csharp
session.Shrink();                                                    // 150 pixels per inch, or what PdfShrinkOptions says
session.Save("small.pdf", PdfSaveOptions.Smallest);
```

Pictures with more pixels than the page can show lose some, photos are compressed more where that saves enough, and
TrueType fonts lose the letters the document does not use. Text, drawings and comments look exactly as before, and
screenshots and masks lose nothing but pixels. Nobody can write further letters with a font that was cut down; those of form
fields stay complete.

## Properties, opening and attachments

```csharp
session.SetProperties(new PdfMetadataEdit { Title = "Contract 2026/17", Authors = ["Example Ltd"] });
session.SetOpening(new PdfPageTarget(2));                            // where a reader begins
session.AddAttachment(new PdfAttachedFile("prices.csv", File.ReadAllBytes("prices.csv")) { Description = "The prices" });
```

`SetViewerPreferences` says how a reader opens the document. `Apply` makes a step of anything else that
`PdfRevisionEdit` can write, such as [layers and requirements](pdf.md#save-several-changes-together).

## Text in scans

```csharp
using FreeSlate.Ocr;

using var scan = PdfEditSession.Open("scan.pdf");
foreach (var page in scan.RecognizeText(new TextRecognizer(), new() { Languages = ["de"] }))
    Console.WriteLine(page.Text);
scan.Save("searchable.pdf");
```

The scan stays as it is. The words lie over it without being seen, so that they can be found, selected and copied, and in a
tagged document they are read aloud. Which pages are scans is found out (`Document.ScannedPages()`), and pages
that have text already are left alone unless `Again` is set.

`TextRecognizer`, in the project `FreeSlate.Ocr`, works on the computer alone and needs no other library. It computes two
networks of [PaddleOCR](https://github.com/PaddlePaddle/PaddleOCR) (PP-OCRv5 mobile, Apache License 2.0) for the languages
with Latin letters, 13 MB together. A page of A4 takes about a second. `TextRecognizer.Open` takes other networks of the same
kind, for example for Cyrillic, Arabic, or Chinese and Japanese. Anything else that reads pictures can take its place if it
implements `IPdfTextRecognizer`.

It is made for print. Handwriting is not its aim, and a dash is read as a hyphen. Pages whose letters are drawings need
`Picture = scan.Document.DrawScan` from `FreeSlate.Skia`, which draws them first.

```csharp
foreach (var page in scan.StraightenScans())                         // before the text is recognized, or afterwards
    Console.WriteLine($"Page {page.Page} by {page.Angle} degrees");
```

`StraightenScans` turns pages straight that went through the scanner askew. It measures the angle at the lines of text, to about
a twentieth of a degree, and up to ten degrees unless told otherwise. A page without lines of text stays as it is. The picture
in the file remains the one that was scanned: it is only drawn turned, together with its recognized text and the links on it.

## Tags

```csharp
var tags = session.AddTags(new()
{
    Language = "en-GB",                                              // without it the letters and the words decide
    Describe = picture => Ask(picture.Page, picture.Area)            // what a picture shows, or null
});
Console.WriteLine($"{tags.Headings} headings, {tags.Tables} tables, {tags.Undescribed.Count} pictures without a description");
```

Tags say what a document consists of, in the order in which it is read: headings, paragraphs, lists, tables and their heads,
captions, notes, formulas, links, fields and pictures. Programs that read it aloud or show it on a small screen go by them, and
so does this engine when it copies text, makes bookmarks or converts a file to Word.

`AddTags` gives them to a document that has none. It concludes from the looks what everything is, by the rules of the
[conversion to Word](pdf-conversion.md): size, weight and numbers make a heading, signs and numbers a list, lines, colors and
columns a table. A table or a paragraph that goes on on the next page stays one. Headers, footers and what only decorates a page
are marked as such and not read aloud. Every page looks and says what it did before.

Looks do not tell everything. Somebody who knows the document has to say what its pictures show (`Undescribed` names the pages
and the places of those without words) and should go through the rest once, so the file does not claim to conform to PDF/UA.
A document that has tags keeps them, and `AddTags` refuses it.

## Files for archives

```csharp
var report = session.SaveArchive("contract-archive.pdf");           // PDF/A-2u, or PDF/A-3u if other files are attached
foreach (var change in report.Changes) Console.WriteLine(change.Text);
if (!report.Conforms) foreach (var problem in report.Problems) Console.WriteLine(problem.Text);

session.SaveArchive("contract-tagged.pdf", new() { Level = PdfArchiveLevel.A, Tags = new() { Language = "en" } });
```

PDF/A (ISO 19005) is the kind of PDF that can still be read and looks the same after decades: everything a page needs is in the
file, and nothing in it depends on other files, programs or the time. `SaveArchive` writes such a file. The open document stays as
it is, and `report.Changes` says what is different in the archive:

- **Fonts.** A font that the document only names becomes part of it. If the computer does not have it, one with the same widths
  takes its place, and nothing moves. A font whose license forbids that is never embedded. Letters whose width, number or place
  in their font contradicts the document are put right, and every letter says which character it is, as far as anybody can tell.
- **Colors** get a profile each. That of an output intent for printing stays, otherwise colors are those of sRGB. Colors made of
  cyan, magenta, yellow and black get a profile of their own, or the one in `PressProfile`. They look then as in most other readers,
  a little less glaring than the simple formula makes them that FreeSlate uses for colors without a profile.
- **Scripts** and actions that start programs, play something or change the page are left out. Links stay.
- **Comments and fields** stay and are printed. Hidden ones are left out. Films, sounds and 3D models cannot be part of an archive:
  the picture that was shown for them becomes a part of the page.
- **Attached files** make it a file of part 3, which allows files of every kind. With `Part = 2` only those stay that are PDF/A files
  themselves.
- **Properties** of other programs are described as the standard asks for, or left out where they are made of several parts.
- Passwords go, and whatever only a printer understood goes too: screens, transfer curves and programs in PostScript.

Level A also needs tags. A document without them gets some first, as `AddTags` makes them, and somebody should look at them.
What cannot be put right, for instance a font that nobody has, stands in `report.Problems`. The file is written all the same but does
not say that it is a PDF/A file. Signed documents and XFA forms are refused, and so are documents that do not allow it.

## Two versions compared

```csharp
using var before = PdfDocument.Open("contract.pdf");
using var after = PdfEditSession.Open("contract-edited.pdf");
var comparison = PdfComparison.Of(before, after.Document);
foreach (var difference in comparison.Differences)
    Console.WriteLine($"{difference.Kind} {difference.Content}: {difference.Before?.Text} -> {difference.After?.Text}");
after.MarkDifferences(comparison);                                   // comments that show them on the pages
after.Save("differences.pdf");
```

Compared are pages, text, its look, pictures, drawings, links, comments and fields; `PdfComparisonOptions` chooses among them.
Pages are paired by what they say, so inserted, deleted and moved ones are found. Text that only stands somewhere else because
of the text before it is no difference, nor are the ends of lines and pages or page numbers. A difference that the header of
every page has is marked once.

For plans and drawings `CompareLooks` in `FreeSlate.Skia` lays one page over the other: a picture shows in gray what both have,
in red what only the old one has and in green what is new.

```csharp
var look = before.CompareLooks(1, after.Document, 1, resolution: 100);
File.WriteAllBytes("look.png", look.Picture);
```

Both pages have to lie in the same place for that. Scans that are shifted against each other are not aligned.

## What a file allows

- **Permissions.** A file that is encrypted can forbid changes, copying, comments or filling in. A session that was opened
  without the owner password keeps to it and throws `UnauthorizedAccessException`. `session.Document.AccessRights` tells the
  rights beforehand.
- **Signatures.** In a signed file only that can be changed which its signatures allow: usually comments and values of fields,
  often nothing. Pages, text, links, bookmarks and new fields are refused. `new PdfSaveOptions { DiscardSignatures = true }`
  writes a copy whose signature fields are empty again.
- **XFA forms.** The pages and the fields of such a form come from a template. It can be filled in, and most other changes are
  refused with `NotSupportedException`.
- **PDF/A and PDF/UA.** A file that claims to follow one of these standards keeps the claim. Whether it still does is not checked:
  write it with `SaveArchive` once more.

Files are read with limits: a document that is made to take endless time or memory raises an exception instead.

## How it is checked

The checks in `tools/PdfCheck` edit files, save them, open the result again and look at it with two libraries that have
nothing to do with FreeSlate, [MuPDF](https://mupdf.com) and [pypdf](https://github.com/py-pdf/pypdf): text and picture
of every page have to be as before where nothing was to change, and different where it was. The engine's own
[validation](pdf.md#checking-a-pdf) must not find anything in a result that was not in the source. Most calls were also
carried out on some 800 files from other projects, standards and programs. The
[feature catalog](../catalog/features/pdf.json) names the checks for each of them (the entries that begin with `editing.`).

```powershell
dotnet build tools/PdfCheck -c Release
cd tools/PdfCheck
python -m unittest test_page_editing test_text_editing test_content_editing test_item_order test_layers test_comment_editing test_archive
```

`PdfCheck edit input.pdf output.pdf steps.json` carries out steps from a file, for example:

```json
{"Steps": [
  {"Do": "delete", "Pages": [3]},
  {"Do": "substitute", "Text": "2025", "To": "2026", "Most": 10},
  {"Do": "watermark", "Watermark": {"Text": "DRAFT", "Angle": 45, "Opacity": 0.3}}
]}
```

## What is missing

- Text does not flow from one column or page to the next, and a letter at the beginning of a paragraph that is several lines
  high does not count as a part of its word.
- `FindText`, `MarkText` and `PageText` read Hebrew and Arabic in the order in which the page draws them if it was not
  written in the order of reading. `ReplaceText` does not have this limit.
- Scripts are never run.
