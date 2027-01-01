using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Fills, outlines and effects of letters.
public sealed partial class SlideSteps
{
    void WordArt()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[5].Part);
        var title = deck.Objects(slide)[0];
        title.Text = "Letters as WordArt";
        SlideShape New(string name, int across, int down, string text)
        {
            var box = deck.AddTextBox(slide, 40 + 300 * across, 130 + 100 * down, 280, 60, text);
            box.Name = name;
            box.Format(new TextFormatting { Size = 48, Bold = true });
            return box;
        }
        string Seen(ShapeLook look) => $"{(look.Filled ? look.Gradient is { } g ? string.Join('-', g.Stops.Select(s => Color(s.Color))) : look.Pattern is { } p ? p.Pattern.ToString() : look.Picture != null ? "picture" : Color(look.Fill) : "hollow")} {(look.Lined ? $"{Color(look.LineColor)} {N(look.LineWidth)}" : "no line")} {look.ShadowNumber}";
        string Of(PresentationDocument d, string name) => Seen(At(d, 1, name).LetterLook);
        string Part(PresentationDocument d, string name, int at, int length) => Seen(d.LetterLook(At(d, 1, name).Paragraphs[0], at, length));

        New("Gradient", 0, 0, "Gradient");
        Does("letters in a gradient", deck, () => At(deck, 1, "Gradient").LetterLook.Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromRgb(0xFF0000)), new GradientStop(1, StyleColor.FromTheme(4))] }, d => Of(d, "Gradient"), "FF0000-theme 4 no line 0");
        New("Outline", 1, 0, "Outline");
        Does("letters with a line round them", deck, () => deck.Together(() =>
        {
            var look = At(deck, 1, "Outline").LetterLook;
            (look.Filled, look.LineColor, look.LineWidth) = (false, StyleColor.FromTheme(5), 2);
        }), d => Of(d, "Outline"), "hollow theme 5 2 0");
        New("Shadow", 2, 0, "Shadow");
        Does("letters with a shadow", deck, () => At(deck, 1, "Shadow").LetterLook.SetShadow(21), d => Of(d, "Shadow"), "none no line 21");
        New("Parts", 0, 1, "In parts");
        Does("some of the letters", deck, () => deck.LetterLook(At(deck, 1, "Parts").Paragraphs[0], 3, 5).Fill = StyleColor.FromTheme(6), d => $"{Part(d, "Parts", 0, 3)} | {Part(d, "Parts", 3, 5)}", "none no line 0 | theme 6 no line 0");
        Does("a glow for two of them", deck, () => deck.LetterLook(At(deck, 1, "Parts").Paragraphs[0], 4, 2).Glow = new ShapeGlow(StyleColor.FromTheme(7), 6), d => string.Join(' ', Enumerable.Range(0, 8).Select(i => d.LetterLook(At(d, 1, "Parts").Paragraphs[0], i, 1).Glow is { } g ? N(g.Radius) : "-")), "- - - - 6 6 - -");
        New("Mirrored", 1, 1, "Mirrored");
        Does("letters with a reflection", deck, () => At(deck, 1, "Mirrored").LetterLook.SetReflection(2), d => At(d, 1, "Mirrored").LetterLook.Reflection is { } r ? $"{N(r.Size)} {N(r.Transparency)}" : "none", "0.58 0.4");
        New("Picture", 2, 1, "Picture");
        Does("letters filled with a picture", deck, () => At(deck, 1, "Picture").LetterLook.SetPicture(Small), d => Of(d, "Picture"), "picture no line 0");
        New("Pattern", 0, 2, "Pattern");
        Does("letters in a pattern with a width for their line", deck, () => deck.Together(() =>
        {
            var look = At(deck, 1, "Pattern").LetterLook;
            (look.Pattern, look.LineWidth) = (new PatternFill(ShapePattern.DarkDiagonalUp, StyleColor.FromTheme(8), StyleColor.FromTheme(0)), 1);
        }), d => Of(d, "Pattern"), "DarkDiagonalUp theme 1 1 0");
        New("Empty", 1, 2, "");
        Does("letters still to be typed", deck, () => At(deck, 1, "Empty").LetterLook.Fill = StyleColor.FromRgb(0x00AA00), d => Of(d, "Empty"), "00AA00 no line 0");
        Does("and typed", deck, () => At(deck, 1, "Empty").Text = "Typed", d => Of(d, "Empty"), "00AA00 no line 0");
        void Ask(string name, string letters, string path, object wanted) => Asks($"Slides[2].Shapes[\"{name}\"].TextFrame2.TextRange{letters}.Font.{path}", wanted);
        Ask("Gradient", "", "Fill.Type", 3);
        Ask("Outline", "", "Fill.Visible", 0);
        Ask("Outline", "", "Line.Weight", 2);
        Ask("Outline", "", "Line.ForeColor.ObjectThemeColor", 6);
        Ask("Shadow", "", "Shadow.Type", 21);
        Ask("Parts", ".Characters(4,5)", "Fill.ForeColor.ObjectThemeColor", 7);
        Ask("Parts", ".Characters(5,2)", "Glow.Radius", 6);
        Ask("Parts", ".Characters(1,3)", "Glow.Radius", 0);
        Ask("Mirrored", "", "Reflection.Type", 2);
        Ask("Picture", "", "Fill.Type", 6);
        Ask("Pattern", "", "Fill.Pattern", 16);
        Ask("Pattern", "", "Line.Visible", -1);
        Ask("Empty", "", "Fill.ForeColor.RGB", 0x00AA00);
        Keep("wordart", deck);

        Refused<ArgumentOutOfRangeException>("more letters than there are", () => deck.LetterLook(title.Paragraphs[0], 10, 20));
        Refused<ArgumentOutOfRangeException>("no letters", () => deck.LetterLook(title.Paragraphs[0], 3, 0));
        Refused<InvalidOperationException>("letters of a picture", () => deck.AddPicture(slide, Small, 10, 10).LetterLook.Lined = true);
        deck.Undo();

        // The titles of all slides, on the master.
        var master = deck.Masters[0];
        Does("the letters of all titles", deck, () => deck.Placeholder(master, PlaceholderKind.Title)!.LetterLook.Gradient = new GradientFill { Degree = 0, Stops = [new GradientStop(0, StyleColor.FromTheme(4)), new GradientStop(1, StyleColor.FromTheme(5))] },
            d => Seen(d.Placeholder(d.Masters[0], PlaceholderKind.Title)!.LetterLook) + " " + Seen(d.LetterLook(d.Placeholder(d.Masters[0], PlaceholderKind.Title)!.Paragraphs[0], 0, 1)), "theme 4-theme 5 no line 0 theme 4-theme 5 no line 0");
        Asks("SlideMaster.Shapes[1].TextFrame2.TextRange.Font.Fill.Type", 3);
        Asks("Slides[2].Shapes[1].TextFrame2.TextRange.Font.Fill.Type", 3);
        Keep("wordart-master", deck);
    }
}
