using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Bullets, numbers, levels of the outline, and the looks of letters and paragraphs as they are read.
sealed partial class SlideSteps
{
    static string Told(SlideBullet b) => b.Kind switch
    {
        SlideBulletKind.None => "none",
        SlideBulletKind.Sign => $"{b.Sign}",
        SlideBulletKind.Number => $"{b.Scheme} from {N(b.Start)}",
        _ => $"picture of {N(b.Picture?.Length ?? 0)} bytes",
    } + (b.Font is { } font ? " in " + font : "") + (b.Color is { } color ? " " + Color(color) : "") + (b.Size is { } size ? " x" + N(size) : "");

    /// <summary>A paragraph's bullet, level, where its text begins and where its bullet.</summary>
    static string Line(PresentationDocument deck, int paragraph)
    {
        var form = deck.FormatOf(paragraph);
        return $"{Told(deck.BulletOf(paragraph))}, level {N(form.ListLevel!.Value)}, {N(form.Left!.Value)} {N(form.FirstLine!.Value)}";
    }

    static string Line(PresentationDocument deck, SlideShape shape, int paragraph) => Line(deck, deck.Shape(shape.Slide, shape.Id)!.Paragraphs[paragraph]);

    static string Lines(PresentationDocument deck, SlideShape shape) => string.Join(" | ", deck.Shape(shape.Slide, shape.Id)!.Paragraphs.Select(p => Line(deck, p)));

    void Bullets()
    {
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(deck.Slides.Count, deck.Layouts[6].Part);
        var box = deck.AddTextBox(slide, 40, 40, 300, 90, "one\ntwo\nthree");
        Is("none at first", "none, level 0, 0 0 | none, level 0, 0 0 | none, level 0, 0 0", Lines(deck, box));
        Does("bullets", deck, () => box.SetBullets(SlideBullet.Of()), d => Lines(d, box), "• in Arial, level 0, 22.5 -22.5 | • in Arial, level 0, 22.5 -22.5 | • in Arial, level 0, 22.5 -22.5");
        Does("numbers instead", deck, () => box.SetBullets(SlideBullet.Numbers()), d => Line(d, box, 0), "arabicPeriod from 1 in +mj-lt, level 0, 27 -27");
        Does("one a level down", deck, () => deck.Format(box.Paragraphs[1], new ParagraphFormatting { ListLevel = 1 }), d => Line(d, box, 1), "arabicPeriod from 1 in +mj-lt, level 1, 63 -27");
        Does("and two more", deck, () => deck.Format(box.Paragraphs[1], new ParagraphFormatting { ListLevel = 3 }), d => Line(d, box, 1), "arabicPeriod from 1 in +mj-lt, level 3, 135 -27");
        Does("roman ones from four on", deck, () => box.SetBullets(SlideBullet.Numbers("romanUcPeriod", 4)), d => Lines(d, box),
            "romanUcPeriod from 4 in +mj-lt, level 0, 31.5 -31.5 | romanUcPeriod from 4 in +mj-lt, level 3, 139.5 -31.5 | romanUcPeriod from 4 in +mj-lt, level 0, 31.5 -31.5");
        Does("none for one", deck, () => deck.SetBullet(box.Paragraphs[1], SlideBullet.None), d => Line(d, box, 1), "none, level 3, 108 0");
        Does("back where it was", deck, () => box.SetBullets(SlideBullet.None), d => Lines(d, box), "none, level 0, 0 0 | none, level 3, 108 0 | none, level 0, 0 0");
        Does("a sign of its own", deck, () => box.SetBullets(SlideBullet.Of("ü", "Wingdings") with { Color = StyleColor.FromRgb(0xC00000), Size = 0.8 }), d => Line(d, box, 0), "ü in Wingdings C00000 x0.8, level 0, 22.5 -22.5");
        Does("a picture", deck, () => deck.SetBullet(box.Paragraphs[2], SlideBullet.Of(Small)), d => Line(d, box, 2), $"picture of {N(Small.Length)} bytes, level 0, 22.5 -22.5");
        // PowerPoint's own steps by the size of the letters.
        foreach (var (size, sign, number) in new[] { (12.0, 13.5, 18.0), (14, 22.5, 27), (20, 27, 36), (28, 36, 40.5), (40, 45, 58.5), (54, 54, 72), (60, 67.5, 90), (80, 90, 108) })
        {
            var sized = deck.AddTextBox(slide, 400, 40, 300, 90, "one");
            sized.Format(new TextFormatting { Size = size });
            sized.SetBullets(SlideBullet.Of());
            var signed = deck.FormatOf(sized.Paragraphs[0]).Left;
            sized.SetBullets(SlideBullet.Numbers());
            Is($"steps of letters of {N(size)}", $"{N(sign)} {N(number)}", $"{N(signed!.Value)} {N(deck.FormatOf(sized.Paragraphs[0]).Left!.Value)}");
            sized.Delete();
        }

        // A place whose layout gives its paragraphs bullets.
        var listed = deck.AddSlide(deck.Slides.Count, deck.Layouts[1].Part);
        var place = deck.Placeholder(listed, PlaceholderKind.Content)!;
        place.Text = "one\ntwo\nthree\nfour\nfive";
        Is("those of the layout", "• in Arial, level 0, 18 -18", Line(deck, place.Paragraphs[0]));
        Does("none here", deck, () => deck.SetBullet(place.Paragraphs[1], SlideBullet.None), d => Line(d, place, 1), "none, level 0, 0 0");
        Does("the same again", deck, () => deck.SetBullet(place.Paragraphs[1], SlideBullet.Of()), d => Line(d, place, 1), "• in Arial, level 0, 36 -36");
        Does("that of its place", deck, () => deck.SetBullet(place.Paragraphs[1], null), d => Line(d, place, 1), "• in Arial, level 0, 18 -18");
        Does("numbers", deck, () => deck.SetBullet(place.Paragraphs[2], SlideBullet.Numbers("alphaLcParenR")), d => Line(d, place, 2), "alphaLcParenR from 1 in +mj-lt, level 0, 40.5 -40.5");
        Does("a level down without an indent", deck, () => deck.Format(place.Paragraphs[3], new ParagraphFormatting { ListLevel = 1 }), d => Line(d, place, 3), "• in Arial, level 1, 54 -18");
        Does("red ones", deck, () => deck.SetBullet(place.Paragraphs[4], SlideBullet.Of() with { Color = StyleColor.FromTheme(5) }), d => Line(d, place, 4), "• in Arial theme 5, level 0, 18 -18");

        // What letters and paragraphs look like.
        string Letters(TextFormatting f) => $"{f.Font} {N(f.Size!.Value)} {f.Color}{(f.Bold == true ? " bold" : "")}{(f.Italic == true ? " italic" : "")}{(f.Underline != "none" ? " " + f.Underline : "")}{(f.Highlight != "none" ? " on " + f.Highlight : "")}";
        var first = place.Paragraphs[0];
        Is("the letters of a place", "Aptos 28 000000", Letters(deck.FormatAt(first, 0)));
        Does("some of them otherwise", deck, () => deck.Format(first, 1, 1, new TextFormatting { Bold = true, Size = 40, Color = "C00000", Font = "Georgia", Underline = "sng", Highlight = "FFFF00" }),
            d => string.Join(" | ", Enumerable.Range(0, 4).Select(i => Letters(d.FormatAt(d.Shape(listed, place.Id)!.Paragraphs[0], i)))), "Aptos 28 000000 | Georgia 40 C00000 bold sng on FFFF00 | Aptos 28 000000 | Aptos 28 000000");
        string Form(ParagraphFormatting f) => $"{f.Alignment} {N(f.Left!.Value)} {N(f.FirstLine!.Value)} before {N(f.Before!.Value)} after {N(f.After!.Value)} lines {(f.Lines is { } l ? N(l) : "-")}";
        Is("the form of a paragraph", "left 18 -18 before 10 after 0 lines 0.9", Form(deck.FormatOf(first)));
        Does("another form", deck, () => deck.Format(first, new ParagraphFormatting { Alignment = "center", Before = 3, After = 6, Lines = 1.5 }), d => Form(d.FormatOf(d.Shape(listed, place.Id)!.Paragraphs[0])), "center 18 -18 before 3 after 6 lines 1.5");

        // A table's cell.
        var table = deck.AddTable(slide, 2, 2, 40, 300, 400);
        table.Table![0, 0].Text = "a\nb";
        Does("bullets in a cell", deck, () => { var cell = table.Table![0, 0]; deck.Together(() => cell.Paragraphs.ToList().ForEach(p => deck.SetBullet(p, SlideBullet.Of()))); }, d => string.Join(" | ", d.Shape(slide, table.Id)!.Table![0, 0].Paragraphs.Select(p => Line(d, p))), "• in Arial, level 0, 22.5 -22.5 | • in Arial, level 0, 22.5 -22.5");
        Refused<ArgumentException>("numbers of no name", () => deck.SetBullet(first, SlideBullet.Numbers("klingon")));
        Refused<ArgumentOutOfRangeException>("a bullet too large", () => deck.SetBullet(first, SlideBullet.Of() with { Size = 9 }));
        Refused<ArgumentOutOfRangeException>("a tenth level", () => deck.Format(first, new ParagraphFormatting { ListLevel = 9 }));

        string Of(int shape, int p) => $"Slides[{deck.Slides.Count - 1}].Shapes[{shape}].TextFrame.TextRange.Paragraphs({p})";
        string In(int p) => $"Slides[{deck.Slides.Count}].Shapes.Placeholders[2].TextFrame.TextRange.Paragraphs({p})";
        Asks($"{Of(1, 1)}.ParagraphFormat.Bullet.Character", 0xFC);
        Asks($"{Of(1, 1)}.ParagraphFormat.Bullet.Font.Name", "Wingdings");
        Asks($"{Of(1, 1)}.ParagraphFormat.Bullet.Font.Color.RGB", 0xC0);
        Asks($"{Of(1, 1)}.ParagraphFormat.Bullet.RelativeSize", 0.8);
        Asks($"{Of(1, 2)}.IndentLevel", 4);
        Asks($"{Of(1, 3)}.ParagraphFormat.Bullet.Type", 3);
        Asks($"Slides[{deck.Slides.Count - 1}].Shapes[1].TextFrame2.TextRange.Paragraphs(2).ParagraphFormat.LeftIndent", 130.5);
        Asks($"Slides[{deck.Slides.Count - 1}].Shapes[1].TextFrame2.TextRange.Paragraphs(2).ParagraphFormat.FirstLineIndent", -22.5);
        Asks($"{In(2)}.ParagraphFormat.Bullet.Type", 1);
        Asks($"{In(3)}.ParagraphFormat.Bullet.Type", 2);
        Asks($"{In(3)}.ParagraphFormat.Bullet.Style", 9);
        Asks($"{In(4)}.IndentLevel", 2);
        Asks($"{In(5)}.ParagraphFormat.Bullet.Font.Color.ObjectThemeColor", 6);
        Asks($"{In(1)}.ParagraphFormat.SpaceAfter", 6);
        Keep("bullets", deck);
    }
}
