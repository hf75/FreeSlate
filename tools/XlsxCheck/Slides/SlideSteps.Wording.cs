using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Letters large and small, formats cleared, lines of an exact height and tab stops.
public sealed partial class SlideSteps
{
    void Wording()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(0, deck.Layouts[6].Part);
        var box = deck.AddTextBox(slide, 40, 40, 800, 60, "x");
        string Made(string text, LetterCase wanted)
        {
            box.Text = text;
            box.ChangeCase(wanted);
            return box.Text;
        }

        // ---- What PowerPoint makes of these texts by TextRange.ChangeCase.
        const string First = "the quick BROWN fox. jumps OVER\nanother LINE's don't e-mail 3rd x.y? yes\vbreak here! \"quoted\" (b) ß éa  two";
        Is("sentences", "The quick BROWN fox. Jumps OVER\nAnother line's don't e-mail 3rd x.Y? Yes\vbreak here! \"Quoted\" (b) ß éa  two", Made(First, LetterCase.Sentence));
        Is("small", "the quick brown fox. jumps over\nanother line's don't e-mail 3rd x.y? yes\vbreak here! \"quoted\" (b) ß éa  two", Made(First, LetterCase.Lower));
        Is("capitals", "THE QUICK BROWN FOX. JUMPS OVER\nANOTHER LINE'S DON'T E-MAIL 3RD X.Y? YES\vBREAK HERE! \"QUOTED\" (B) ß ÉA  TWO", Made(First, LetterCase.Upper));
        Is("words", "The Quick BROWN Fox. Jumps OVER\nAnother Line's Don't E-mail 3rd X.Y? Yes\vBreak Here! \"Quoted\" (B) ß Éa  Two", Made(First, LetterCase.Words));
        Is("turned round", "THE QUICK brown FOX. JUMPS over\nANOTHER line'S DON'T E-MAIL 3RD X.Y? YES\vBREAK HERE! \"QUOTED\" (B) ß ÉA  TWO", Made(First, LetterCase.Toggled));
        foreach (var (text, sentence, words) in new[]
        {
            ("I am A man with iPhone and McDonald of the USA's e-MAIL NATO-Treffen U.S.A. x2Y ÄÖ HELLO2 2ND O'NEIL O’NEIL aB Ab AB a B",
                "I am A man with iphone and mcdonald of the usa's e-mail nato-treffen U.S.A. X2y ÄÖ HELLO2 2ND O'NEIL O’NEIL ab ab AB a B",
                "I Am A Man With Iphone And Mcdonald Of The Usa's E-mail Nato-treffen U.S.A. X2y ÄÖ HELLO2 2ND O'NEIL O’NEIL Ab Ab AB A B"),
            ("THE QUICK BROWN FOX. AND MORE", "The quick brown fox. And more", "The Quick Brown Fox. And More"),
            ("hello   world,again;now:here/there_under+plus&and(x)[y]{z}<w>=v*u#t@s", "Hello   world,again;now:here/there_under+plus&and(x)[y]{z}<w>=v*u#t@s", "Hello   World,again;now:here/There_under+plus&and(x)[y]{z}<w>=v*u#t@s"),
            ("one... two.three . four ?five !six (seven) \"eight\" 'nine' „zehn“ «elf» … zwölf", "One... Two.Three . four ?Five !Six (seven) \"eight\" 'nine' „zehn“ «elf» … zwölf",
                "One... Two.Three . Four ?Five !Six (Seven) \"Eight\" 'Nine' „Zehn“ «Elf» … Zwölf"),
            ("1. first 2) second", "1. First 2) second", "1. First 2) Second"),
            ("mixedCASE WORDs oF tHe", "Mixedcase words of the", "Mixedcase Words Of The"),
        })
        {
            Is("sentences of " + text[..10], sentence, Made(text, LetterCase.Sentence));
            Is("words of " + text[..10], words, Made(text, LetterCase.Words));
        }

        // ---- Some letters, each with its look.
        box.Text = "one two three";
        int P() => deck.Shape(slide, box.Name)!.Paragraphs[0];
        deck.Format(P(), 2, 4, new TextFormatting { Bold = true });
        deck.Format(P(), 6, 5, new TextFormatting { Italic = true });
        Does("capitals keep the looks of their letters", deck, () => deck.ChangeCase(P(), 0, 13, LetterCase.Upper), d => d.Shape(slide, box.Name)!.Text ?? "", "ONE TWO THREE");
        Is("the bold ones", "True False", $"{deck.FormatAt(P(), 3).Bold} {deck.FormatAt(P(), 7).Bold}");
        Does("some letters small", deck, () => deck.ChangeCase(P(), 4, 6, LetterCase.Lower), d => d.Shape(slide, box.Name)!.Text ?? "", "ONE two thREE");
        Refused<ArgumentOutOfRangeException>("letters behind the last", () => deck.ChangeCase(P(), 10, 6, LetterCase.Lower));
        Asks($"Slides[1].Shapes[\"{box.Name}\"].TextFrame.TextRange.Text", "ONE two thREE");
        Asks($"Slides[1].Shapes[\"{box.Name}\"].TextFrame.TextRange.Characters(4,1).Font.Bold", -1);
        Asks($"Slides[1].Shapes[\"{box.Name}\"].TextFrame.TextRange.Characters(8,1).Font.Italic", -1);

        // ---- Formats cleared: links stay, and what the paragraph says (measured).
        var body = deck.AddSlide(1, deck.Layouts[1].Part);
        var text2 = deck.Placeholder(body, PlaceholderKind.Content)!;
        text2.Text = "one two three\nfour";
        text2.Format(new TextFormatting { Bold = true, Size = 30, Color = "FF0000", Font = "Georgia", VerticalAlign = "superscript" });
        text2.Format(new ParagraphFormatting { Alignment = "center", Lines = 2 });
        deck.SetLink(text2.Paragraphs[0], 0, 3, SlideLink.To("https://example.com/"));
        string Look(PresentationDocument d, int paragraph, int at) => d.Placeholder(body, PlaceholderKind.Content)!.Paragraphs[paragraph] is var p && d.FormatAt(p, at) is var f ? $"{f.Bold} {N(f.Size ?? 0)} {f.Color} {f.Font} {f.VerticalAlign} {d.FormatOf(p).Alignment} {N(d.FormatOf(p).Lines ?? 0)} {d.LinkAt(p, at)?.Target}" : "";
        var usual = "False 28 000000 Aptos baseline center 2 ";
        Is("as formatted", "True 30 FF0000 Georgia superscript center 2 ", Look(deck, 0, 5));
        Does("some letters cleared", deck, () => deck.ClearFormat(text2.Paragraphs[0], 4, 3), d => $"{Look(d, 0, 5)} | {Look(d, 0, 9)}", usual + " | True 30 FF0000 Georgia superscript center 2 ");
        Does("all cleared", deck, text2.ClearFormat, d => $"{Look(d, 1, 0)} | {Look(d, 0, 9)} | " + d.LinkAt(d.Placeholder(body, PlaceholderKind.Content)!.Paragraphs[0], 0)?.Target, usual + " | " + usual + " | https://example.com/");
        var written = Encoding.UTF8.GetString(Entry(deck.ToArray(), deck.Slides[1].Part.TrimStart('/')));
        Is("letters alike in one run", "one, two three,four", string.Join(',', Regex.Matches(written, "<a:t>([^<]*)</a:t>").Select(m => m.Groups[1].Value)));
        Asks("Slides[2].Shapes[2].TextFrame.TextRange.Font.Size", 28);
        Asks("Slides[2].Shapes[2].TextFrame.TextRange.Font.Bold", 0);
        Asks("Slides[2].Shapes[2].TextFrame.TextRange.ParagraphFormat.Alignment", 2);
        Asks("Slides[2].Shapes[2].TextFrame.TextRange.Characters(1,3).ActionSettings[1].Hyperlink.Address", "https://example.com/");

        // ---- Lines of an exact height, and tab stops.
        var tabs = deck.AddTextBox(body, 40, 300, 500, 100, "a\tb\tc\td\ne\tf\tg");
        string Form(PresentationDocument d, int paragraph) => d.FormatOf(d.Shape(body, tabs.Name)!.Paragraphs[paragraph]) is var f
            ? $"{N(f.Lines ?? 0)} {N(f.LinesExactly ?? 0)} {string.Join(", ", f.Tabs!.Select(t => $"{t.Alignment} {N(t.Position)}"))} {N(f.DefaultTab ?? 0)}" : "";
        Is("lines and tab stops of a new box", "1 0  72", Form(deck, 0));
        Does("lines of 21.5 points", deck, () => tabs.Format(new ParagraphFormatting { LinesExactly = 21.5 }), d => Form(d, 1), "0 21.5  72");
        Does("tab stops", deck, () => deck.Format(tabs.Paragraphs[0], new ParagraphFormatting { Tabs = [new(250, "right"), new(100), new(180, "center"), new(300.5, "decimal")] }), d => Form(d, 0), "0 21.5 left 100, center 180, right 250, decimal 300.5 72");
        Does("tab stops every 40 points", deck, () => deck.Format(tabs.Paragraphs[1], new ParagraphFormatting { DefaultTab = 40 }), d => Form(d, 1), "0 21.5  40");
        Refused<ArgumentException>("another alignment", () => tabs.Format(new ParagraphFormatting { Tabs = [new(1, "middle")] }));
        Refused<ArgumentOutOfRangeException>("a tab stop before the edge", () => tabs.Format(new ParagraphFormatting { Tabs = [new(-1)] }));
        Refused<ArgumentException>("more than 32", () => tabs.Format(new ParagraphFormatting { Tabs = [.. Enumerable.Range(1, 33).Select(i => new TextTab(i))] }));
        var shape = $"Slides[2].Shapes[\"{tabs.Name}\"].TextFrame2.TextRange";
        Asks(shape + ".Paragraphs(1).ParagraphFormat.TabStops.Count", 4);
        Asks(shape + ".Paragraphs(1).ParagraphFormat.TabStops[2].Position", 180);
        Asks(shape + ".Paragraphs(1).ParagraphFormat.TabStops[2].Type", 2);
        Asks(shape + ".Paragraphs(1).ParagraphFormat.TabStops[4].Type", 4);
        Asks(shape + ".Paragraphs(2).ParagraphFormat.TabStops.DefaultSpacing", 40);
        Asks(shape + ".ParagraphFormat.SpaceWithin", 21.5);
        Asks(shape + ".ParagraphFormat.LineRuleWithin", 0);
        Does("no tab stops again", deck, () => deck.Format(tabs.Paragraphs[0], new ParagraphFormatting { Tabs = [], Lines = 1 }), d => Form(d, 0), "1 0  72");
        deck.Undo();

        // ---- The color of links: that of the theme, unless the letters get one.
        var linked = deck.AddTextBox(body, 40, 420, 500, 40, "one link, two links");
        deck.SetLink(linked.Paragraphs[0], 4, 4, SlideLink.To("https://example.com/one"));
        deck.SetLink(linked.Paragraphs[0], 14, 5, SlideLink.To("https://example.com/two"));
        string Own(PresentationDocument d) => string.Join(' ', Regex.Matches(Encoding.UTF8.GetString(Entry(d.ToArray(), d.Slides[1].Part.TrimStart('/'))), "<a:hlinkClick.*?(?:/a:hlinkClick>|</a:rPr>)", RegexOptions.Singleline).TakeLast(2).Select(m => m.Value.Contains("hlinkClr", StringComparison.Ordinal)));
        Is("links are of the theme's color", "False False", Own(deck));
        Does("a link gets a color", deck, () => deck.Format(linked.Paragraphs[0], 4, 4, new TextFormatting { Color = "C00000" }), Own, "True False");
        Does("the letters of another are filled", deck, () => deck.LetterLook(linked.Paragraphs[0], 14, 5).Fill = StyleColor.FromRgb(0x00B050), Own, "True True");
        Does("the first is of the theme's again", deck, () => deck.Format(linked.Paragraphs[0], 4, 4, new TextFormatting { Color = "auto" }), Own, "False True");
        Does("so is the second with its formats cleared", deck, () => deck.ClearFormat(linked.Paragraphs[0], 14, 5), Own, "False False");
        deck.Undo();
        Asks($"Slides[2].Shapes[\"{linked.Name}\"].TextFrame.TextRange.Characters(15,5).Font.Color.RGB", 0x50B000);

        // ---- The language letters are proofread in.
        string Tongue(PresentationDocument d) => string.Join(' ', new[] { 0, 12, 19 }.Select(i => d.FormatAt(d.Shape(body, linked.Name)!.Paragraphs[0], i).Language));
        var spoken = Tongue(deck).Split(' ')[0];
        Does("words in French", deck, () => deck.Format(linked.Paragraphs[0], 10, 4, new TextFormatting { Language = "fr-FR" }), Tongue, $"{spoken} fr-FR {spoken}");
        Asks($"Slides[2].Shapes[\"{linked.Name}\"].TextFrame.TextRange.Characters(11,3).LanguageID", 1036);
        Does("words that are not proofread", deck, () => deck.Format(linked.Paragraphs[0], 0, 3, new TextFormatting { Language = "none" }), Tongue, $"none fr-FR {spoken}");
        Does("all in British English", deck, () => linked.Format(new TextFormatting { Language = "en-GB" }), Tongue, "en-GB en-GB en-GB");
        deck.Undo();
        Refused<ArgumentException>("a language by its name", () => linked.Format(new TextFormatting { Language = "French" }));
        Keep("wording", deck);
    }
}
