# Working with presentations

FreeSlate opens presentations, shows their slides, changes them as PowerPoint does and saves them again. It has no window
of its own: this is the engine a program for slides puts its window around. The guide goes through what such a program
needs, in the order it needs it. The samples belong together: each goes on with the `deck` and the shapes of the ones
before.

Places and lengths are in points, 72 to an inch, measured from the left and the top edge of the slide. What PowerPoint
refuses throws an `InvalidOperationException` and leaves the presentation as it was.

- [Opening and saving](#opening-and-saving)
- [Slides](#slides)
- [Text](#text)
- [Shapes](#shapes)
- [Looks](#looks)
- [Pictures, films and sounds](#pictures-films-and-sounds)
- [Tables](#tables)
- [Charts and SmartArt](#charts-and-smartart)
- [Backgrounds, footers, sections, sizes](#backgrounds-footers-sections-sizes)
- [Masters, layouts, themes](#masters-layouts-themes)
- [Notes, comments, properties](#notes-comments-properties)
- [Finding and links](#finding-and-links)
- [The slide show](#the-slide-show)
- [Showing slides](#showing-slides)
- [Undo](#undo)
- [How it is checked](#how-it-is-checked)
- [What is missing](#what-is-missing)

## Opening and saving

```csharp
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;

using var deck = PresentationDocument.New();            // or PresentationDocument.Open("deck.pptx", password: "…")
var cover = deck.Slides[0];
deck.Placeholder(cover, PlaceholderKind.CenteredTitle)!.Text = "The harbour in spring";
deck.Placeholder(cover, PlaceholderKind.Subtitle)!.Text = "Report for the council";
deck.Save("harbour.pptx");
deck.Save("secret.pptx", password: "gull");             // asked for on opening
```

`New` makes a presentation of one title slide, 960 by 540 points unless another size is given (`New(720, 540)` is 4:3). Its
master, its nine layouts and its theme are of the engine's own design. `Open` looks at the content of a file, not at its
name:

| Files | Read | Written |
|---|---|---|
| `.pptx`, `.potx`, `.ppsx`, `.pptm`, `.potm`, `.ppsm`, also with a password | yes | yes |
| `.odp`, its template `.otp`, also with a password, and `.fodp` ([OpenDocument](opendocument.md), LibreOffice) | yes | yes |
| `.odg`, `.otg`, `.fodg` (drawings of LibreOffice), a page a slide | yes | yes |
| `.thmx` (themes of Office), a new presentation in the theme's design | yes | yes |
| `.ppt` of PowerPoint 97 to 2003 | no | no |

`Save` writes the kind the name asks for. What was not changed stays as it was, byte for byte, and so does what the engine
does not act on. Macros are kept in the kinds that hold some; the engine does not run those of presentations. A file with a
digital signature (`IsSigned`, `VerifySignatures`) loses it when it is saved changed, as in PowerPoint.

## Slides

```csharp
var ships = deck.AddSlide(1, "Title and Content");      // the place in the list, and the layout by its name or its part
deck.Placeholder(ships, PlaceholderKind.Title)!.Text = "Ships";
var list = deck.Placeholder(ships, PlaceholderKind.Content)!;
list.Text = "Ferries\nTo the islands\nFreight\nCruises";

var plan = deck.AddSlide(2, "Title Only");
var draft = deck.DuplicateSlide(plan);                  // with its notes, charts and diagrams
deck.MoveSlide(draft, 1);
deck.HideSlide(draft);                                  // the show passes over it
deck.SetLayout(draft, "Two Contents");                  // what its places hold goes into those of the new layout
Console.WriteLine(string.Join(", ", deck.Slides.Select(s => deck.LayoutOf(s).Name + (s.Hidden ? " (hidden)" : ""))));
// Title Slide, Two Contents (hidden), Title and Content, Title Only
deck.DeleteSlide(draft);

using (var last = PresentationDocument.New())           // slides of another presentation
{
    last.AddSlide(1, "Comparison");
    var taken = deck.InsertSlides(3, last, [last.Slides[1].Id]);
    Console.WriteLine(deck.LayoutOf(taken[0]).Name);    // Comparison
    deck.DeleteSlide(taken[0]);
}
```

A slide goes by its id, which it keeps wherever it is moved; `deck.Slides` lists them in their order and stands for the ids
too. `deck.Layouts` names the layouts. `ResetSlide` gives the places of a slide the position, the size and the looks of its
layout again.

`InsertSlides` is PowerPoint's "Reuse Slides": slides come with their notes, comments, transitions and effects and take the
design of the slide before them, each the layout of its kind; with `keepsDesign` they keep their looks, and their master comes
along once. Slides of another size are fitted. A link to a slide that does not come along goes; PowerPoint leaves it leading
to whatever slide has that number.

`Placeholder` finds the place a layout has for a title, a text or a picture. `SetPicture`, `SetTable`, `SetChart` and
`SetSmartArt` put something else than a text into it; a place that is filled and deleted goes whole.

## Text

Every paragraph has an id, a place in it is an offset in its text; a line break, a field and an equation count as one
character. The ids outlast changes and undoing.

```csharp
var first = list.Paragraphs[0];
deck.Insert(first, deck.Text(first).Length, " and boats");
var second = deck.Split(first, 7);                      // as Enter does; Join takes the break away again
deck.Join(first);
deck.Format(first, 0, 7, new TextFormatting { Bold = true, Color = "accent2" });     // RRGGBB or a color of the theme
deck.Format(list.Paragraphs[1], new ParagraphFormatting { ListLevel = 1 });          // a level down, with the bullet of that level
Console.WriteLine($"{deck.Text(first)}: {deck.FormatAt(first, 0).Color}, {deck.FormatAt(first, 0).Size} points");
// Ferries and boats: DD7A2E, 24 points

deck.SetBullet(list.Paragraphs[2], SlideBullet.Numbers("arabicPeriod", start: 2));
deck.SetBullet(list.Paragraphs[3], SlideBullet.Of("ü", "Wingdings") with { Color = StyleColor.FromTheme(6) });
Console.WriteLine(deck.BulletOf(list.Paragraphs[2]).Kind);                           // Number

deck.ChangeCase(list.Paragraphs[2], 0, 7, LetterCase.Upper);                         // Change Case, sentences and words as PowerPoint tells them
deck.ClearFormat(list.Paragraphs[2], 0, 7);                                          // Clear All Formatting
list.Format(new TextFormatting { Language = "en-GB" });                              // the language it is proofread in; none for not at all
deck.Format(list.Paragraphs[2], new ParagraphFormatting { LinesExactly = 30, Tabs = [new TextTab(200, "right")] });
Console.WriteLine(deck.Text(list.Paragraphs[2]));                                    // FREIGHT
```

Typed text takes the looks of the letters before it. Each change fits the shape anew, where the text shrinks to its shape or
the shape grows with its text. `FormatAt`, `FormatOf` and `BulletOf` tell what letters and paragraphs look like in the end,
after all they take from their shape, the layout, the master and the theme.

## Shapes

```csharp
deck.Placeholder(plan, PlaceholderKind.Title)!.Text = "The crossing";
var quay = deck.AddShape(plan, "roundRect", 90, 150, 170, 70, "Quay");      // any of the 187 shapes, by the names files have
var ferry = deck.AddShape(plan, "ellipse", 400, 150, 170, 70, "Ferry");
var tower = deck.AddFreeform(plan, "M 700 220 L 720 130 L 740 220 Z");      // a path as SVG writes them, in points
var way = deck.Connect(plan, ConnectorKind.Elbow, quay, ferry);             // glued to both, from the nearest sites
way.Look.LineEnd = new LineHead(LineHeadKind.Triangle);
ferry.Place(400, 300, 170, 70);                                             // the connector follows
Console.WriteLine($"{way.Begin!.Value.Shape.Text} to {way.End!.Value.Shape.Text}, to {way.Ends.End.Top:0}");   // Quay to Ferry, to 335

deck.Align(plan, [quay, ferry], ShapeAlignment.Left);
deck.Distribute(plan, [quay, ferry, tower]);
var group = deck.Group(plan, quay, ferry, way);
group.Width *= 1.2;                                                         // its members grow with it
group.Name = "Crossing";
group.Description = "The ferry leaves from the quay";                       // the alternative text
Console.WriteLine($"{group.Members.Count} in {deck.Shape(plan, "Crossing")!.Name}, {deck.Objects(plan).Count} on the slide");   // 3 in Crossing, 3 on the slide
group.Ungroup();

var sign = quay.Duplicate();
sign.Rotation = 15;
sign.SendToBack();
sign.CopyTo(cover, 40, 440);                                                // or into another presentation: CopyTo(other, slide)
sign.Delete();
```

`Objects` lists what lies on a slide from the back to the front, `Shape` finds one by its id or its name. `AddTextBox`,
`AddLine` and `AddConnector` make the other kinds. `Adjust` drags the yellow handles of a shape, `Flip` mirrors it,
`BringForward` and `SendBackward` move it by one step, `Hidden` hides it. A copy in another presentation brings the
pictures, charts and links it needs along and takes the colors of its new theme.

## Looks

```csharp
var look = quay.Look;
look.Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromTheme(4, 0.4)), new GradientStop(1, StyleColor.FromTheme(4))] };
look.LineColor = StyleColor.FromRgb(0x1F3F60);
look.LineWidth = 2.25;
look.LineDash = LineDash.Dash;
look.Shadow = new ShapeShadow { Blur = 8, Distance = 4, Transparency = 0.5 };
look.Glow = new ShapeGlow(StyleColor.FromTheme(5), 6);
ferry.Style = 12;                                       // the quick styles of the gallery, 1 to 42
ferry.CopyLookTo(tower);                                // the Format Painter
tower.Look.Pattern = new PatternFill(ShapePattern.WideDiagonalUp, StyleColor.FromTheme(8), StyleColor.FromTheme(0));

quay.Room.Anchor = TextAnchor.Bottom;                   // where the text stands in the shape
quay.Room.Margins = (4, 4, 4, 4);
quay.Room.Fitting = TextFitting.ShrinkText;

tower.LetterLook.Glow = new ShapeGlow(StyleColor.FromTheme(4), 5);   // all letters of a shape; deck.LetterLook(paragraph, 0, 5) is that of some
tower.Look.Solid = new ShapeSolid { Depth = 12, Top = new ShapeBevel(BevelKind.Circle, 4, 4), Camera = "obliqueTopRight" };
Console.WriteLine($"{look.LineWidth}, {ferry.Style}, {quay.Room.Fitting}, {tower.Look.Solid?.Depth}");   // 2.25, 12, ShrinkText, 12
```

`ShapeLook` is the same class as on sheets: a filling of one color, a gradient, a pattern or a picture, its transparency,
the line with its dashes, ends and compound kind, shadow, glow, soft edges and reflection. `StyleColor.FromTheme` counts the colors of
the theme from 0 (background 1, text 1, background 2, text 2, the accents, links) and makes them lighter or darker by a part. `Room` has
the margins, the anchor, the columns and the direction of a shape's text, whether it wraps, and its bending as WordArt (`Warp`).

`LetterLook` is the same class for letters: what fills them, a line round them, their shadow, glow and reflection. `Solid` has an
object stand in space, with its depth, bevels, material, turns, camera and light; that of the letters is `Room.Solid`.

`CopyLookTo` gives other objects, also of another presentation, the look of one: fill, line, effects and style, and the letters,
paragraphs and room of its text. Words, outlines, places and links stay.

## Pictures, films and sounds

```csharp
var gallery = deck.AddSlide(3, "Title Only");
deck.Placeholder(gallery, PlaceholderKind.Title)!.Text = "From the quay";
var photo = deck.AddPicture(gallery, File.ReadAllBytes("photo.jpg"), 60, 130, width: 300);      // PNG, JPEG, GIF, BMP, TIFF, SVG, EMF, WMF
photo.Crop = new PictureCrop(Left: 0.1, Top: 0, Right: 0.1, Bottom: 0);                           // parts of the picture's size
photo.PictureLook.Brightness = 0.1;
photo.PictureLook.Transparency = 0.2;
photo.Preset = "ellipse";                                                                       // cropped to a shape
photo.SetPicture(File.ReadAllBytes("other.png"));                                               // another one, in the same frame

var film = deck.AddVideo(gallery, File.ReadAllBytes("ferry.mp4"), 420, 130, width: 360);
film.Media.Start = MediaStart.Automatically;
film.Media.TrimStart = 0.5;
film.Media.Volume = 0.4;
var gulls = deck.AddAudio(gallery, File.ReadAllBytes("gulls.wav"), 420, 400);
gulls.Media.Loops = true;
Console.WriteLine($"{film.Kind} of {film.Media.Length:0.0} s, starts {film.Media.Start}");      // Video of 4.0 s, starts Automatically

var cargo = deck.AddEmbedded(gallery, "Ship;Berths\nAlbatross;420\n"u8.ToArray(), "ships.csv", 840, 440);    // any file, as an icon or with a picture
Console.WriteLine($"{cargo.Embedded!.FileName}, {cargo.Embedded.Content!.Length} bytes");               // ships.csv, 26 bytes
```

A picture stands in the size its file gives, or fills the size it is given. Films and sounds are MP4, M4A, MOV, MP3, WAV, WMV
and others by their content; the engine plays none and draws the picture a film shows before it is played, which can be
given (`poster`). 3D models (binary glTF files) are put in with `AddModel` and turned with `SetModel`. Files of other programs
are embedded with `AddEmbedded`; `Embedded` gives their bytes and takes others with `Update`.

## Tables

```csharp
var times = deck.AddSlide(4, "Title Only");
deck.Placeholder(times, PlaceholderKind.Title)!.Text = "Times of sailing";
var table = deck.AddTable(times, rows: 3, columns: 4, left: 60, top: 140, width: 640).Table!;
foreach (var (column, text) in new[] { "To", "First", "Last", "Ships" }.Index())
    table[0, column].Text = text;
foreach (var (row, texts) in new[] { new[] { "North Island", "6:10", "21:40", "4" }, ["South Island", "7:00", "19:30", "2"] }.Index())
    foreach (var (column, text) in texts.Index())
        table[row + 1, column].Text = text;
table.AddRows(3);                                       // like the row above
table.Merge(3, 0, 1, 3).Text = "No ships on 24 December";
table.SetColumnWidth(0, 300);
table.SetStyle("Medium Style 2 - Accent 3");            // one of SlideTable.Styles
table.BandedRows = false;
table[3, 0].Fill = StyleColor.FromTheme(5, 0.8);
table.SetLines(0, 0, 1, 4, CellLines.Bottom, new TableLine(3, StyleColor.FromTheme(3)));
Console.WriteLine($"{table.Rows} rows, {table.Columns} columns, {table.Cells.Count} cells");   // 4 rows, 4 columns, 14 cells
```

Rows and columns are added, taken away, moved, sized and distributed; cells are merged and split, filled with all a shape is
filled with, and have margins, an anchor and a direction of their text. A row is at least as high as its text, the frame of the table follows.

## Charts and SmartArt

```csharp
var numbers = deck.AddSlide(5, "Title Only");
deck.Placeholder(numbers, PlaceholderKind.Title)!.Text = "Passengers";
var passengers = deck.AddChart(numbers, ChartKind.Column, new object?[,]
{
    { null, "Ferries", "Cruises" },
    { "March", 4200, 800 },
    { "April", 6100, 1900 },
    { "May", 7400, 3100 },
}, left: 60, top: 130, width: 520, height: 340);
passengers.ChangeChart(chart =>                         // the Chart of sheets, with all it has
{
    chart.Title = "Spring 2027";
    chart.Legend = LegendPosition.Bottom;
    chart.Series[0].Labels = new DataLabels { Value = true };
    chart.Style = Chart.StylesFor(chart.Kind)[2];
});
passengers.ChangeChart(chart => chart.Series[1].Kind = ChartKind.Line);
Console.WriteLine($"{passengers.Chart!.Series.Count} series, one a {passengers.Chart.Series[1].Kind}");   // 2 series, one a Line

var steps = deck.AddSmartArt(numbers, "process1", "Book\nBoard\nSail", left: 610, top: 180, width: 300, height: 240);
steps.ChangeSmartArt(diagram =>
{
    diagram.Colors = "colorful1";
    diagram.Points[2].Text = "Sail away";
});
Console.WriteLine(string.Join(" > ", steps.SmartArt!.Points.Select(p => p.Text)));      // Book > Board > Sail away
```

A chart keeps its data in a workbook inside the presentation, which the engine makes and PowerPoint opens with "Edit Data".
`SetChartData` gives it other data. Charts and diagrams are changed in a callback, which is one change to undo; what
`Chart` and `SmartArt` give outside of it is a copy to read from. Both are the objects of
[sheets](workbooks.md#tables-pivot-tables-charts).

Cells and charts of a [workbook](workbooks.md) that is there already are put on slides as they are:

```csharp
using var book = Workbook.Create();
var berths = book.Sheets[0];
foreach (var (row, (ship, count)) in new[] { ("Albatross", 420), ("Heron", 180), ("Petrel", 96) }.Index())
    (berths[row + 1, 0], berths[row + 1, 1]) = (ship, count);
(berths["A1"], berths["B1"]) = ("Ship", "Berths");
berths.Format("A1:B1", new FormatChange { Bold = true, Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = StyleColor.FromTheme(5, 0.8) } });
var beds = deck.AddSlide(6, "Title Only");
deck.Placeholder(beds, PlaceholderKind.Title)!.Text = "Berths";
deck.AddTable(beds, berths, "A1:B4", left: 60, top: 150, width: 300);
var bars = deck.AddChart(beds, berths.AddChart(ChartKind.Bar, "A1:B4", 200, 10, 400, 260), left: 420, top: 150);
Console.WriteLine($"{bars.Chart!.Kind} of {bars.Chart.Sheet["B2"]}, {bars.Chart.Sheet["B3"]} and {bars.Chart.Sheet["B4"]}");   // Bar of 420, 180 and 96
```

The table shows what the cells show, in their letters, fills, borders and alignments, and knows nothing of the workbook
afterwards. A chart brings the cells it shows along, as values; with `wholeWorkbook: true` it brings the whole workbook, which
everybody who has the presentation can then read.

A text becomes a diagram, and a diagram a group of shapes, as with PowerPoint's Convert:

```csharp
var orders = deck.AddTextBox(beds, 60, 330, 300, 120, "Load\nCast off\nSail");
var chain = orders.ConvertToSmartArt("chevron1");                     // a point for each paragraph, in the place of the text box
var pieces = chain.ConvertToShapes();
Console.WriteLine(string.Join(", ", pieces.Members.Select(m => $"{m.Preset} '{m.Text}'")));   // chevron 'Load', chevron 'Cast off', chevron 'Sail'
```

## Backgrounds, footers, sections, sizes

```csharp
deck.Background(cover).Fill = StyleColor.FromTheme(2);              // with all a shape is filled with; null: the layout's
foreach (var slide in deck.Slides.Skip(1))
{
    var foot = deck.Footers(slide);
    (foot.Footer, foot.ShowsNumber, foot.DateFormat) = ("Port authority", true, 1);     // Date is a date that stays as it is
}
var opening = deck.AddSection("Opening", cover);
var facts = deck.AddSection("Facts", times);
deck.MoveSection(facts, 0);                                         // with its slides
deck.MoveSection(facts, 1);
deck.FirstSlideNumber = 1;                                          // the number the first slide shows
deck.SetSlideSize(720, 540, SlideFit.EnsureFit);                    // 4:3: everything smaller, as in PowerPoint
Console.WriteLine($"{deck.Sections.Count} sections, {deck.Sections[1].Slides.Count} slides in {deck.Sections[1].Name}");   // 2 sections, 3 slides in Facts
deck.Undo();
Console.WriteLine(deck.SlideSize);                                  // (960, 540)
```

## Masters, layouts, themes

```csharp
var master = deck.Masters[0];                                       // its id goes wherever a slide's goes, and a layout's too
deck.Placeholder(master, PlaceholderKind.Title)!.Format(new TextFormatting { Color = "1F3F60" });   // the titles of all slides
deck.AddShape(master, "wave", 880, 500, 60, 20).Name = "Sign";      // on all slides, under everything else

var views = deck.AddLayout(master, "Gallery");
deck.AddPlaceholder(views, PlaceholderKind.Picture, 60, 130, 400, 300, "The photo on the left");
deck.AddPlaceholder(views, PlaceholderKind.Picture, 500, 130, 400, 300, "The photo on the right");
var sights = deck.AddSlide(deck.Slides.Count, "Gallery");
Console.WriteLine(string.Join(", ", deck.Objects(sights).Select(s => s.Name)));
// Title 1, Picture Placeholder 2, Picture Placeholder 3
deck.DeleteSlide(sights);

deck.Theme = deck.Theme with { HeadingFont = "Georgia" };           // the colors, the fonts and the effects
deck.Save("harbour.thmx");                                          // the theme with its masters, for PowerPoint and for us
using (var plain = PresentationDocument.New(720, 540))
{
    plain.ApplyTheme(File.ReadAllBytes("harbour.thmx"));            // of a theme, a template or another presentation
    Console.WriteLine($"{plain.Theme.HeadingFont}, {plain.Layouts[^1].Name}");      // Georgia, Gallery
}
```

A master holds what all its slides have in common, a layout what those made from it have. Both are changed with the members
slides have; what is done to the text of a place there is done to its level on every slide, as in the view of masters. `SceneOf`
draws them. Layouts are added, copied, moved, renamed and deleted; one that slides use stays.

`ApplyTheme` is the gallery of designs: all slides, or those named, take the master, and each goes to the layout of its kind.
What stood where the old layout had it goes where the new one has it, what was moved stays. Of a document or a workbook it takes
the colors, fonts and effects, and so does `ApplyThemeScheme` with the files of a user's own colors or fonts.

## Notes, comments, properties

```csharp
deck.SetNotes(ships, "Ask the harbour master for the numbers of May.");
var question = deck.AddComment(ships, "Is the list complete?", "Ann", left: 300, top: 90);
deck.Reply(question, "The pilot boats are missing.", "Ben");
deck.Resolve(question);
var thread = deck.Comments(ships)[0];
Console.WriteLine($"{thread.Author}: {thread.Text} ({thread.Replies.Count} reply, done: {thread.Done})");   // Ann: Is the list complete? (1 reply, done: True)
deck.SetProperties(deck.Properties with { Title = "The harbour in spring", Author = "Port authority" });
```

A presentation that has comments of PowerPoint 2019 and before gets more of that kind, any other the conversations of
today. Names and dates are the program's to give: the engine asks nobody who the user is.

## Finding and links

```csharp
foreach (var match in deck.Find("island"))
    Console.WriteLine($"slide {deck.Slides.ToList().FindIndex(s => s.Id == match.Slide) + 1}: {match.Text}");
// slide 2: island
// slide 5: Island
// slide 5: Island
Console.WriteLine(deck.ReplaceAll("Island", "Isle", matchCase: true));                  // 2
deck.ReplaceFont("Calibri", "Georgia");

deck.SetLink(first, 0, 7, SlideLink.ToSlide(times, "To the table"));                    // of letters
quay.Link = SlideLink.Next;                                                             // of a shape
ferry.Link = SlideLink.To("https://example.com/ferries");
Console.WriteLine($"{deck.LinkAt(first, 2)!.Kind}, {quay.Link.Kind}, {ferry.Link.Target}");   // Slide, NextSlide, https://example.com/ferries
```

`Find` goes through the slides with their tables and groups, and through the notes.

## The slide show

```csharp
foreach (var slide in deck.Slides)
    deck.SetTransition(slide, new SlideTransition(SlideTransitionKind.Push, TransitionDirection.Up) { Seconds = 0.8 });
deck.SetTransition(cover, new SlideTransition(SlideTransitionKind.Fade) { After = 5 });       // goes on by itself after 5 s

list.AddEffectByParagraph(SlideEffectKind.FlyIn);                   // a click for each paragraph of the first level
var arrives = ferry.AddEffect(SlideEffectKind.Wipe);
arrives.Direction = EffectDirection.Left;
var swings = quay.AddEffect(SlideEffectKind.GrowShrink, EffectStart.WithPrevious);
(swings.Amount, swings.Seconds, swings.AutoReverse) = (1.2, 0.4, true);
ferry.AddPath("M 0 0 L 0.3 0.1", EffectStart.AfterPrevious);        // in parts of the slide
ferry.AddExit(SlideEffectKind.Fade).Trigger = tower;                // when the tower is clicked on
Console.WriteLine(string.Join(", ", deck.Effects(plan).Select(e => $"{e.Class} {e.Kind} {e.Start}")));
// Entrance Wipe OnClick, Emphasis GrowShrink WithPrevious, Path Path AfterPrevious, Exit Fade OnClick
deck.Effects(plan)[1].MoveTo(0);

deck.SetCustomShow("For the press", [plan, cover]);                 // some of the slides in an order of their own
deck.Show = deck.Show with { Loops = true, CustomShow = "For the press" };                  // the dialog Set Up Show
tower.Link = SlideLink.ToShow("For the press", returns: true);
```

There are all transitions of PowerPoint's gallery, with their directions, and the effects of its list with their timing: start,
delay, length, repeating, ease, sounds, letters one by one, what happens to the object afterwards. `ClearEffects` takes them
away, `CopyEffectsTo` is the Animation Painter. `Show` says who shows the slides, which of them, whether the show loops, what
moves and is heard, and the color of the pen.

## Showing slides

```csharp
var scene = deck.Scene(1);                                          // what the slide shows, as vectors
File.WriteAllBytes("slide.png", SkiaScene.Png(scene));              // or SkiaScene.Draw(scene, canvas)
deck.Save("harbour.pptx");
PptxConverter.ToFile("harbour.pptx", "harbour.html");               // the whole show in one file, for a browser
using (var pdf = File.Create("harbour.pdf"))
    PdfExport.FromPptx("harbour.pptx", pdf);
Console.WriteLine($"{scene.Width} x {scene.Height}");               // 960 x 540
```

A slide a change touched is drawn anew, the others keep their scene. A `PageScene` knows where each character stands, for
the cursor and the selection of an editor: `deck` is an `IEditableDocument`, which `Editing.EditSession` types into.

## Undo

```csharp
var before = deck.Changes;
deck.Together(() =>                                                 // several changes, undone in one step
{
    ferry.Look.Fill = StyleColor.FromTheme(7);
    ferry.Text = "The ferry";
});
Console.WriteLine($"{deck.Changes - before} change, {deck.CanUndo}");   // 1 change, True
deck.Undo();
deck.Redo();
```

Every change can be undone and redone. One that fails, also in the middle of `Together`, leaves the presentation as it was
before.

## How it is checked

The steps of `XlsxCheck small slides` make each change, undo it, do it again, save the presentation, read it again and compare; what
was undone has to be the same file, byte for byte. `XlsxCheck slide-truth` opens the presentations they made in PowerPoint,
asks it by its object model what each object is, and puts PowerPoint's picture of each slide beside the engine's. The effects of a
presentation that holds all effects of PowerPoint's list are laid anew from what the engine reads of them and compared with what PowerPoint wrote.
The [feature catalog](../catalog/features/pptx.md) says for every feature how it is drawn.

## What is missing

What a file has of all this is kept in it, unless something else is said.

- Files: `.ppt` of PowerPoint 97 to 2003, running the macros of a presentation, signing. Presentations saved as "Strict Open
  XML" are shown, not changed.
- No masters are made from nothing: they come with a theme, a template or another presentation. The masters of notes and
  handouts are not changed.
- Effects of the parts of charts and diagrams are played, not made.
- Text inside charts and diagrams is found by neither `Find` nor `ReplaceAll`. Equations are shown, not made.
- Pictures: background removal, the artistic effects and the compression of PowerPoint. Films and sounds are trimmed for the
  show, and stay whole in the file. Ink is placed, copied and deleted like other objects, but no strokes are drawn with it.
- Shapes are not merged with one another (union, fragments), and their points are not edited one by one.
- OpenDocument: what one of the two formats has no words for gets lost between them ([what is lost](opendocument.md#what-is-lost)).
