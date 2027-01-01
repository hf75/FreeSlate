using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// A presentation made from nothing.
sealed partial class SlideSteps
{
    void News()
    {
        var english = CultureInfo.GetCultureInfo("en-US");
        foreach (var (name, width, height) in new[] { ("wide", 960.0, 540.0), ("standard", 720.0, 540.0), ("upright", 540.0, 780.0) })
        {
            var deck = PresentationDocument.New(width, height, culture: english);
            Is($"{name}: what it begins with", $"1 slide of {N(width)} by {N(height)}, 9 layouts, 0 changes", $"{N(deck.Slides.Count)} slide of {N(deck.SlideSize.Width)} by {N(deck.SlideSize.Height)}, {N(deck.Layouts.Count)} layouts, {N(deck.Changes)} changes");
            Is($"{name}: its places", "CenteredTitle Subtitle", string.Join(' ', deck.Objects(deck.Slides[0]).Select(s => s.Placeholder)));
            Is($"{name}: saved as it was made", true, deck.ToArray().AsSpan().SequenceEqual(PresentationDocument.Open(deck.ToArray()).ToArray()));
            deck.Placeholder(deck.Slides[0], PlaceholderKind.CenteredTitle)!.Text = "How a river finds its way to the sea";
            deck.Placeholder(deck.Slides[0], PlaceholderKind.Subtitle)!.Text = "A talk about slopes, bends and patience";
            for (var i = 1; i < deck.Layouts.Count; i++)
            {
                var slide = deck.AddSlide(i, deck.Layouts[i].Part);
                foreach (var place in deck.Objects(slide).Where(s => s.Placeholder != null).ToList())
                {
                    switch (place.Placeholder)
                    {
                        case PlaceholderKind.Title:
                            place.Text = "Water always takes the steepest way down";
                            break;
                        case PlaceholderKind.Body:
                            place.Text = "Above the valley";
                            break;
                        case PlaceholderKind.Content:
                            place.Text = "Springs feed the brook\nRain and melting snow\nGround water, all year\nIt never stops\nThe valley bends it";
                            foreach (var (at, level) in new[] { (1, 1), (2, 1), (3, 2) })
                                deck.Format(place.Paragraphs[at], new ParagraphFormatting { ListLevel = level });
                            break;
                        case PlaceholderKind.Picture:
                            place.SetPicture(Fields(320, 180));
                            break;
                    }
                }
            }
            foreach (var slide in deck.Slides)
            {
                var foot = deck.Footers(slide);
                (foot.ShowsNumber, foot.Footer, foot.Date) = (true, "Rivers", "1 January 2027");
            }
            Is($"{name}: no place is left empty", "", string.Join(' ', deck.Slides.SelectMany(s => deck.Objects(s)).Where(s => s.Placeholder is not null and not PlaceholderKind.Picture && s.Text is null or "").Select(s => s.Name)));
            // What quick styles take from the theme.
            var styles = deck.AddSlide(deck.Slides.Count, deck.Layouts[5].Part);
            deck.Placeholder(styles, PlaceholderKind.Title)!.Text = "Quick styles of the design";
            for (var i = 0; i < 42; i++)
                deck.AddShape(styles, "roundRect", width * (0.06 + 0.127 * (i % 7)), height * (0.24 + 0.115 * (i / 7)), width * 0.115, height * 0.09, N(i + 1)).Style = i + 1;
            Asks("Slides.Count", deck.Slides.Count);
            Asks("SlideMaster.CustomLayouts.Count", 9);
            Asks("SlideMaster.CustomLayouts[2].Name", "Title and Content");
            Asks("SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB", 0xB06C2B);
            Asks("SlideMaster.Theme.ThemeFontScheme.MinorFont[1].Name", "Calibri");
            Asks("PageSetup.SlideWidth", width);
            Asks("PageSetup.SlideHeight", height);
            Asks("Slides[1].Shapes.Title.TextFrame.TextRange.Text", "How a river finds its way to the sea");
            Asks("Slides[1].CustomLayout.Name", "Title Slide");
            Asks("Slides[2].Shapes.Placeholders[2].TextFrame.TextRange.Paragraphs(4).IndentLevel", 3);
            Asks("Slides[2].Shapes.Placeholders[2].TextFrame.TextRange.LanguageID", 1033);
            if (name == "standard")
                Asks("PageSetup.SlideSize", 1);
            Keep("new-" + name, deck);
        }

        // It is a presentation as any other: everything can be changed in it.
        var plain = PresentationDocument.New(font: "Verdana", headings: "Georgia", culture: CultureInfo.GetCultureInfo("de-DE"));
        var first = plain.Slides[0];
        Does("the first title", plain, () => plain.Placeholder(first, PlaceholderKind.CenteredTitle)!.Text = "Neu", d => d.Placeholder(first, PlaceholderKind.CenteredTitle)!.Text ?? "", "Neu");
        Does("another layout", plain, () => plain.SetLayout(first, plain.Layouts[1].Part), d => $"{d.LayoutOf(first).Name}: {string.Join(' ', d.Objects(first).Select(s => s.Placeholder))}", "Title and Content: Title Content");
        Does("notes", plain, () => plain.SetNotes(first, "Langsam sprechen"), d => d.Notes(first), "Langsam sprechen");
        Does("another size", plain, () => plain.SetSlideSize(720, 540), d => $"{N(d.SlideSize.Width)} {N(d.SlideSize.Height)}", "720 540");
        Asks("Slides[1].Shapes.Title.TextFrame.TextRange.Font.Name", "Georgia");
        Asks("Slides[1].Shapes.Title.TextFrame.TextRange.LanguageID", 1031);
        Asks("SlideMaster.Theme.ThemeFontScheme.MajorFont[1].Name", "Georgia");
        Keep("new-german", plain);
        Refused<ArgumentOutOfRangeException>("a slide without room", () => PresentationDocument.New(50, 540));
        Refused<ArgumentException>("without a font", () => PresentationDocument.New(font: " "));
    }
}
