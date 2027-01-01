using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Masters and layouts changed as slides are, what slides take of them, and layouts added, copied, moved and taken away.
sealed partial class SlideSteps
{
    /// <summary>The names of the layouts of the first master.</summary>
    static string Named(PresentationDocument d) => string.Join(", ", d.Masters[0].Layouts.Select(l => l.Name.ReplaceLineEndings(" ")));

    static string Text(PresentationDocument d, string part) => System.Text.Encoding.UTF8.GetString(Entry(d.ToArray(), part.TrimStart('/')));

    void Masters()
    {
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        var master = deck.Masters[0];
        Is("masters: a presentation's", "1 Office 12 2147483648 2147483649 2147483660", $"{deck.Masters.Count} {master.Name} {master.Layouts.Count} {master.Id} {master.Layouts[0].Id} {deck.Layouts[^1].Id}");
        SlideShape Of(PresentationDocument d, uint page, PlaceholderKind kind) => d.Placeholder(page, kind)!;
        string Look(PresentationDocument d, uint page, PlaceholderKind kind, int paragraph = 0)
        {
            var p = Of(d, page, kind).Paragraphs[paragraph];
            var (letters, form, bullet) = (d.FormatAt(p, 0), d.FormatOf(p), d.BulletOf(p));
            return $"{N(letters.Size!.Value)} {letters.Font} {letters.Color}{(letters.Bold == true ? " bold" : "")}{(letters.Italic == true ? " italic" : "")} {form.Alignment} {N(form.Left!.Value)} {N(form.FirstLine!.Value)} {N(form.Before!.Value)} {(bullet.Kind == SlideBulletKind.Sign ? bullet.Sign : bullet.Kind)}";
        }
        Is("masters: a title's look", "44 Aptos Display 000000 left 0 0 0 None", Look(deck, master, PlaceholderKind.Title));
        Is("masters: a text's look", "24 Aptos 000000 left 54 -18 5 •", Look(deck, master, PlaceholderKind.Body, 1));
        // Whatever letters of a place are given a look, all of their level get it, here and on the slides.
        var slide = deck.Slides[0];
        Does("a title's letters", deck, () => deck.Format(Of(deck, master, PlaceholderKind.Title).Paragraphs[0], 0, 3, new TextFormatting { Size = 40, Color = "FF0000" }),
            d => $"{Look(d, d.Masters[0], PlaceholderKind.Title)} / {Look(d, d.Layouts[1], PlaceholderKind.Title)}", "40 Aptos Display FF0000 left 0 0 0 None / 40 Aptos Display FF0000 left 0 0 0 None");
        Does("a title in the middle", deck, () => Of(deck, master, PlaceholderKind.Title).Format(new ParagraphFormatting { Alignment = "center" }), d => Look(d, d.Masters[0], PlaceholderKind.Title), "40 Aptos Display FF0000 center 0 0 0 None");
        Does("a level of the text", deck, () => deck.Format(Of(deck, master, PlaceholderKind.Body).Paragraphs[1], 0, 2, new TextFormatting { Bold = true }),
            d => $"{Look(d, d.Masters[0], PlaceholderKind.Body)} / {Look(d, d.Masters[0], PlaceholderKind.Body, 1)}", "28 Aptos 000000 left 18 -18 10 • / 24 Aptos 000000 bold left 54 -18 5 •");
        Does("the font of all levels", deck, () => Of(deck, master, PlaceholderKind.Body).Format(new TextFormatting { Font = "Georgia" }),
            d => $"{Look(d, d.Masters[0], PlaceholderKind.Body)} / {Look(d, d.Masters[0], PlaceholderKind.Body, 4)}", "28 Georgia 000000 left 18 -18 10 • / 18 Georgia 000000 left 162 -18 5 •");
        Does("the bullet of a level", deck, () => deck.SetBullet(Of(deck, master, PlaceholderKind.Body).Paragraphs[0], SlideBullet.Of("→")), d => Look(d, d.Layouts[1], PlaceholderKind.Content), "28 Georgia 000000 left 18 -18 10 →");
        Does("no bullet on a level", deck, () => deck.SetBullet(Of(deck, master, PlaceholderKind.Body).Paragraphs[3], SlideBullet.None), d => Look(d, d.Masters[0], PlaceholderKind.Body, 3), "18 Georgia 000000 left 108 0 5 None");
        Does("the space before a level", deck, () => deck.Format(Of(deck, master, PlaceholderKind.Body).Paragraphs[2], new ParagraphFormatting { Before = 12 }), d => Look(d, d.Masters[0], PlaceholderKind.Body, 2), "20 Georgia 000000 left 90 -18 12 •");
        Does("a footer's letters", deck, () => Of(deck, master, PlaceholderKind.Footer).Format(new TextFormatting { Size = 9, Color = "accent2" }), d => Look(d, d.Masters[0], PlaceholderKind.Footer), "9 Aptos E97132 center 0 0 0 None");
        Does("the place of a title", deck, () => Of(deck, master, PlaceholderKind.Title).Place(50, 28.75, 800, 104.37), d => $"{Place(Of(d, d.Masters[0], PlaceholderKind.Title))} / {Place(Of(d, d.Layouts[5], PlaceholderKind.Title))}", "50,28.75 800x104.37 / 50,28.75 800x104.37");

        // Objects under all slides, and the background of them.
        Does("a shape on a master", deck, () => deck.Together(() => deck.AddShape(deck.Masters[0], "rect", 800, 10, 100, 30).Name = "Logo"), d => $"{d.Shape(d.Masters[0], "Logo")!.Id} {Place(d.Shape(d.Masters[0], "Logo")!)} {d.Objects(d.Slides[0]).Count}", "7 800,10 100x30 2");
        Does("a picture on a master", deck, () => deck.AddPicture(deck.Masters[0], Small, 20, 20, 40, 40), d => $"{d.Objects(d.Masters[0]).Count} {d.Objects(d.Masters[0])[^1].Kind}", "7 Picture");
        Does("a text box on a layout", deck, () => deck.AddTextBox(deck.Layouts[0], 20, 500, 200, 20, "Confidential"), d => $"{d.Objects(d.Layouts[0])[^1].Text} {d.Objects(d.Layouts[0]).Count}", "Confidential 6");
        Does("its text changed", deck, () => deck.Replace(deck.Objects(deck.Layouts[0])[^1].Paragraphs[0], 0, 12, "Draft"), d => d.Objects(d.Layouts[0])[^1].Text!, "Draft");
        Does("a master's background", deck, () => deck.Background(deck.Masters[0]).Fill = StyleColor.FromRgb(0xF4F8FF), d => $"{d.HasBackground(d.Masters[0])} {d.HasBackground(d.Slides[0])}", "True False");

        // A layout says only what differs from its master.
        var layout = deck.Layouts[1].Id;
        Does("a layout's title", deck, () => Of(deck, layout, PlaceholderKind.Title).Format(new TextFormatting { Size = 30, Bold = true }), d => $"{Look(d, d.Layouts[1], PlaceholderKind.Title)} / {Look(d, d.Layouts[5], PlaceholderKind.Title)}",
            "30 Aptos Display FF0000 bold center 0 0 0 None / 40 Aptos Display FF0000 center 0 0 0 None");
        Does("a level of a layout", deck, () =>
        {
            var level = Of(deck, layout, PlaceholderKind.Content).Paragraphs[1];
            deck.Together(() =>
            {
                deck.Format(level, 0, 1, new TextFormatting { Size = 17 });
                deck.Format(level, new ParagraphFormatting { Alignment = "right" });
            });
        }, d => Look(d, d.Layouts[1], PlaceholderKind.Content, 1), "17 Georgia 000000 bold right 54 -18 5 •");
        Does("a layout's prompt", deck, () => Of(deck, layout, PlaceholderKind.Title).Text = "Write a title", d => $"{Of(d, d.Layouts[1], PlaceholderKind.Title).Text} {Text(d, d.Layouts[1].Part).Contains("hasCustomPrompt=\"1\"", StringComparison.Ordinal)}", "Write a title True");
        Does("a prompt typed", deck, () => deck.Insert(Of(deck, deck.Layouts[5].Id, PlaceholderKind.Title).Paragraphs[0], 0, "Title: "),
            d => $"{Of(d, d.Layouts[5], PlaceholderKind.Title).Text} {Text(d, d.Layouts[5].Part).Contains("hasCustomPrompt=\"1\"", StringComparison.Ordinal)}", "Title: Mastertitelformat bearbeiten True");

        // Layouts of its own.
        uint made = 0;
        Does("a new layout", deck, () => made = deck.AddLayout(deck.Masters[0], "Speaker", 2), d => $"{Named(d)} / {string.Join(", ", d.Objects(d.Layouts[2]).Select(o => $"{o.Name} {Place(o)}"))}",
            "Titelfolie, Titel und Inhalt, Speaker, Abschnitts- überschrift, Zwei Inhalte, Vergleich, Nur Titel, Leer, Inhalt mit Überschrift, Bild mit Überschrift, Titel und vertikaler Text, Vertikaler Titel und Text, Titel und Text / "
            + "Title 1 50,28.75 800x104.37, Date Placeholder 2 66,500.5 216x28.75, Footer Placeholder 3 318,500.5 324x28.75, Slide Number Placeholder 4 678,500.5 216x28.75");
        PlaceholderKind[] kinds = [PlaceholderKind.Picture, PlaceholderKind.Body, PlaceholderKind.Content, PlaceholderKind.Chart, PlaceholderKind.Table, PlaceholderKind.SmartArt, PlaceholderKind.Media, PlaceholderKind.ClipArt, PlaceholderKind.Subtitle];
        Does("its places", deck, () => deck.Together(() =>
        {
            deck.AddPlaceholder(made, kinds[0], 60, 150, 200, 300);
            deck.AddPlaceholder(made, kinds[1], 280, 150, 300, 60, "Name of the speaker");
            for (var i = 2; i < kinds.Length; i++)
                deck.AddPlaceholder(made, kinds[i], 280 + 90 * (i - 2), 250, 80, 200);
        }), d => string.Join(", ", d.Objects(d.Layouts[2]).Skip(4).Select(o => $"{o.Name} {o.Placeholder}")), string.Join(", ", kinds.Select((k, i) => $"{(k switch { PlaceholderKind.Body => "Text Placeholder",
            PlaceholderKind.ClipArt => "Online Image Placeholder", PlaceholderKind.Subtitle => "Subtitle", _ => k + " Placeholder" })} {5 + i} {k}")));
        Does("a slide made from it", deck, () => deck.Together(() =>
        {
            var at = deck.AddSlide(deck.Slides.Count, deck.Layouts[2]);
            deck.Placeholder(at, PlaceholderKind.Title)!.Text = "Ada";
            deck.Placeholder(at, PlaceholderKind.Body)!.Text = "Speaker";
            deck.Placeholder(at, PlaceholderKind.Picture)!.SetPicture(Small);
        }), d => $"{d.LayoutOf(d.Slides[^1]).Name}: {string.Join(", ", d.Objects(d.Slides[^1]).Take(3).Select(o => $"{o.Text ?? o.Kind.ToString()} {Place(o)}"))}", "Speaker: Ada 50,28.75 800x104.37, Picture 60,150 200x300, Speaker 280,150 300x60");
        Does("a layout copied", deck, () => deck.DuplicateLayout(deck.Layouts[1]), d => string.Join(", ", d.Layouts.Take(4).Select(l => l.Name)), "Titelfolie, Titel und Inhalt, 1_Titel und Inhalt, Speaker");
        Does("the copy copied", deck, () => deck.DuplicateLayout(deck.Layouts[2]), d => string.Join(", ", d.Layouts.Take(4).Select(l => l.Name)), "Titelfolie, Titel und Inhalt, 1_Titel und Inhalt, 2_Titel und Inhalt");
        Does("a layout renamed", deck, () => deck.RenameLayout(deck.Layouts[2], "Content & more"), d => d.Layouts[2].Name, "Content & more");
        Does("a layout moved", deck, () => deck.MoveLayout(deck.Layouts[2], 0), d => string.Join(", ", d.Layouts.Take(3).Select(l => l.Name)), "Content & more, Titelfolie, Titel und Inhalt");
        Does("a layout moved down", deck, () => deck.MoveLayout(deck.Layouts[0], 4), d => string.Join(", ", d.Layouts.Take(5).Select(l => l.Name)), "Titelfolie, Titel und Inhalt, 2_Titel und Inhalt, Speaker, Content & more");
        Does("a layout taken away", deck, () => deck.DeleteLayout(deck.Layouts[2]), d => $"{string.Join(", ", d.Layouts.Take(4).Select(l => l.Name))} {d.Layouts.Count}", "Titelfolie, Titel und Inhalt, Speaker, Content & more 14");
        Refused<InvalidOperationException>("a layout that is used", () => deck.DeleteLayout(deck.Layouts[0]));
        Refused<InvalidOperationException>("the only master", () => deck.DeleteMaster(deck.Masters[0]));
        Refused<InvalidOperationException>("a second title", () => deck.AddPlaceholder(deck.Layouts[2], PlaceholderKind.Title, 0, 0, 100, 100));
        Refused<InvalidOperationException>("a place on a slide", () => deck.AddPlaceholder(deck.Slides[0], PlaceholderKind.Body, 0, 0, 100, 100));
        Refused<InvalidOperationException>("a picture's place on a master", () => deck.AddPlaceholder(deck.Masters[0], PlaceholderKind.Picture, 0, 0, 100, 100));
        Refused<ArgumentException>("a layout with a slide's number", () => deck.RenameLayout(deck.Slides[0], "No"));
        Refused<ArgumentException>("a master hidden", () => deck.HideSlide(deck.Masters[0]));
        Does("the footers of a master gone", deck, () => deck.Together(() =>
        {
            Of(deck, deck.Masters[0], PlaceholderKind.Date).Delete();
            Of(deck, deck.Masters[0], PlaceholderKind.SlideNumber).Delete();
        }), d => $"{d.Placeholder(d.Masters[0], PlaceholderKind.Date) == null} {d.Objects(d.Masters[0]).Count}", "True 5");
        Does("one of them back", deck, () => deck.AddPlaceholder(deck.Masters[0], PlaceholderKind.SlideNumber, 678, 500.5, 216, 28.75), d => $"{Place(d.Placeholder(d.Masters[0], PlaceholderKind.SlideNumber)!)} {d.Placeholder(d.Masters[0], PlaceholderKind.SlideNumber)!.Text}", "678,500.5 216x28.75 ‹#›");

        // Slides count from another number.
        Does("numbers from another one", deck, () => deck.FirstSlideNumber = 5, d => $"{d.FirstSlideNumber}", "5");
        Does("a number shown", deck, () => deck.Footers(deck.Slides[1]).ShowsNumber = true, d => d.Placeholder(d.Slides[1], PlaceholderKind.SlideNumber)!.Text!, "6");
        Does("numbers from zero", deck, () => deck.FirstSlideNumber = 0, d => $"{d.FirstSlideNumber} {d.Placeholder(d.Slides[1], PlaceholderKind.SlideNumber)!.Text}", "0 1");
        Refused<ArgumentOutOfRangeException>("a number below zero", () => deck.FirstSlideNumber = -1);

        const string pattern = "SlideMaster.TextStyles";
        Asks("SlideMaster.Shapes.Title.Left", 50);
        Asks("SlideMaster.Shapes.Title.TextFrame2.TextRange.Font.Size", 40);
        Asks("SlideMaster.Shapes.Title.TextFrame2.TextRange.Font.Fill.ForeColor.RGB", 255);
        Asks("SlideMaster.Shapes.Title.TextFrame2.TextRange.ParagraphFormat.Alignment", 2);
        Asks(pattern + "[2].Levels[1].Font.Size", 40);
        Asks(pattern + "[3].Levels[2].Font.Bold", -1);
        Asks(pattern + "[3].Levels[1].Font.Name", "Georgia");
        Asks(pattern + "[3].Levels[1].ParagraphFormat.Bullet.Character", 8594);
        Asks(pattern + "[3].Levels[4].ParagraphFormat.Bullet.Visible", 0);
        Asks(pattern + "[3].Levels[3].ParagraphFormat.SpaceBefore", 12);
        Asks("SlideMaster.Shapes[\"Logo\"].Left", 800);
        Asks("SlideMaster.Background.Fill.ForeColor.RGB", 0xFFF8F4);
        Asks("SlideMaster.CustomLayouts.Count", 14);
        Asks("SlideMaster.CustomLayouts[3].Name", "Speaker");
        Asks("SlideMaster.CustomLayouts[3].Shapes.Placeholders.Count", 13);
        Asks("SlideMaster.CustomLayouts[3].Shapes.Placeholders[5].PlaceholderFormat.Type", 18);
        Asks("SlideMaster.CustomLayouts[3].Shapes.Placeholders[6].TextFrame.TextRange.Text", "Name of the speaker");
        Asks("SlideMaster.CustomLayouts[4].Name", "Content & more");
        Asks("SlideMaster.CustomLayouts[2].Shapes.Title.TextFrame2.TextRange.Font.Size", 30);
        Asks("SlideMaster.CustomLayouts[2].Shapes.Title.TextFrame2.TextRange.Text", "Write a title");
        Asks("SlideMaster.CustomLayouts[2].Shapes[2].TextFrame2.TextRange.Paragraphs(2).Font.Size", 17);
        Asks("SlideMaster.CustomLayouts[2].Shapes[2].TextFrame2.TextRange.Paragraphs(2).ParagraphFormat.Alignment", 3);
        Asks("Slides[6].CustomLayout.Name", "Speaker");
        Asks("Slides[6].Shapes[2].Width", 200);
        Asks("PageSetup.FirstSlideNumber", 0);
        Asks("Slides[2].SlideNumber", 1);
        Keep("masters", deck);
    }
}
