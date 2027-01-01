using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// The colors and fonts of a presentation's theme, designs taken from other files, and theme files of its own.
sealed partial class SlideSteps
{
    static string Themed(WorkbookTheme theme) => $"{theme.Name} {string.Join(' ', theme.Colors.Select(c => c.ToString("X6")))} {theme.HeadingFont} / {theme.BodyFont}";

    /// <summary>The masters with the number of their layouts, and where the first objects of each slide stand.</summary>
    static string Designed(PresentationDocument d) => $"{string.Join(", ", d.Masters.Select(m => $"{m.Name} {m.Layouts.Count}"))}: "
        + string.Join("; ", d.Slides.Select(s => $"{d.LayoutOf(s).Name} {string.Join(' ', d.Objects(s).Take(2).Select(Place))}"));

    void Themes()
    {
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        const string office = "FFFFFF 000000 E8E8E8 0E2841 156082 E97132 196B24 0F9ED5 A02B93 4EA72E 467886 96607D";
        Is("themes: a presentation's", $"Office {office} Aptos Display / Aptos", Themed(deck.Theme));
        Does("colors of the theme", deck, () => deck.Theme = deck.Theme.WithColor(4, 0xC00000).WithColor(1, 0x112233), d => $"{Themed(d.Theme)} {d.FormatAt(d.Placeholder(d.Slides[0], PlaceholderKind.CenteredTitle)!.Paragraphs[0], 0).Color}",
            $"Office {office.Replace("156082", "C00000", StringComparison.Ordinal).Replace("000000", "112233", StringComparison.Ordinal)} Aptos Display / Aptos 112233");
        Does("fonts of the theme", deck, () => deck.Theme = deck.Theme with { HeadingFont = "Georgia", BodyFont = "Verdana" },
            d => $"{d.Theme.HeadingFont} / {d.Theme.BodyFont} {d.FormatAt(d.Placeholder(d.Slides[1], PlaceholderKind.Title)!.Paragraphs[0], 0).Font} {d.FormatAt(d.Placeholder(d.Slides[1], PlaceholderKind.Body)!.Paragraphs[0], 0).Font}", "Georgia / Verdana Georgia Verdana");
        Does("a theme's name", deck, () => deck.Theme = deck.Theme with { Name = "House" }, d => $"{d.Masters[0].Name}", "House");
        Refused<ArgumentException>("eleven colors", () => deck.Theme = deck.Theme with { Colors = [.. deck.Theme.Colors.Skip(1)] });
        Refused<ArgumentException>("a font without a name", () => deck.Theme = deck.Theme with { BodyFont = "" });
        Asks("SlideMaster.Theme.ThemeColorScheme.Colors(1).RGB", 0x332211);
        Asks("SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB", 0xC0);
        Asks("SlideMaster.Theme.ThemeFontScheme.MajorFont[1].Name", "Georgia");
        Asks("SlideMaster.Theme.ThemeFontScheme.MinorFont[1].Name", "Verdana");
        Asks("Designs[1].Name", "House");
        Keep("themes", deck);

        // A piece of one theme in another file, from a workbook and back.
        using var book = Workbook.Create();
        book.Theme = book.Theme.WithColor(5, 0x00AA66) with { Name = "Numbers", HeadingFont = "Cambria", BodyFont = "Arial" };
        Does("the colors of a workbook", deck, () => deck.ApplyThemeScheme(ThemeScheme.Colors, book.SaveThemeScheme(ThemeScheme.Colors, "Green")), d => $"{d.Theme.Colors[5]:X6} {d.Theme.BodyFont} {d.Theme.Name}", "00AA66 Verdana House");
        Does("the fonts of a workbook", deck, () => deck.ApplyThemeScheme(ThemeScheme.Fonts, book.SaveThemeScheme(ThemeScheme.Fonts, "Two")), d => $"{d.Theme.HeadingFont} / {d.Theme.BodyFont}", "Cambria / Arial");
        Refused<InvalidDataException>("fonts where colors are wanted", () => deck.ApplyThemeScheme(ThemeScheme.Colors, book.SaveThemeScheme(ThemeScheme.Fonts, "Two")));
        book.ApplyThemeScheme(ThemeScheme.Fonts, PresentationDocument.New(font: "Tahoma").SaveThemeScheme(ThemeScheme.Fonts, "One"));
        Is("themes: a presentation's fonts in a workbook", "Tahoma", book.Theme.BodyFont);
        Does("the theme of a workbook", deck, () => deck.ApplyTheme(book.ToArray()), d => $"{d.Masters[0].Name} {d.Theme.BodyFont} {d.Theme.Colors[5]:X6} {d.Masters.Count}", "Numbers Tahoma 00AA66 1");
        Refused<InvalidDataException>("a file that is none", () => deck.ApplyTheme([1, 2, 3, 4]));

        // The design of another presentation, for all slides, in the places its layouts have.
        var house = PresentationDocument.New(font: "Verdana");
        house.Theme = house.Theme.WithColor(4, 0x008060) with { Name = "Quiet" };
        house.AddShape(house.Masters[0], "rect", 0, 530, 960, 10);
        var file = house.SaveTheme();
        var design = PresentationDocument.Open(Corpus("text-basic"));
        const string own = "Quiet 10: Title Slide 84.48,120 729.6x170 84.48,308 729.6x90; Titel und Text 52.8,24 854.4x78 52.8,124 854.4x350; Title Only 52.8,24 854.4x78 40,130 880x24.23; "
            + "Title Only 52.8,24 854.4x78 40,130 205x115; Titel und Text 52.8,24 854.4x78 52.8,124 854.4x350";
        Does("the design of a theme file", design, () => design.ApplyTheme(file), Designed, own);
        var changes = design.Changes;
        design.ApplyTheme(file);
        Is("themes: the same design again changes nothing", 0, design.Changes - changes);
        Is("themes: what the master shows comes along", "6 0,530 960x10", $"{design.Objects(design.Masters[0]).Count} {Place(design.Objects(design.Masters[0])[^1])}");
        Asks("Designs.Count", 1);
        Asks("Designs[1].Name", "Quiet");
        Asks("SlideMaster.CustomLayouts.Count", 10);
        Asks("Slides[2].CustomLayout.Name", "Titel und Text");
        Asks("Slides[2].Shapes[2].Left", 52.8);
        Asks("SlideMaster.Theme.ThemeFontScheme.MinorFont[1].Name", "Verdana");
        Keep("themes-all", design);

        var some = PresentationDocument.Open(Corpus("text-basic"));
        Does("a design for one slide", some, () => some.ApplyTheme(file, [some.Slides[1]]), d => $"{string.Join(", ", d.Masters.Select(m => $"{m.Name} {m.Layouts.Count}"))} {Place(d.Objects(d.Slides[1])[0])} {Place(d.Objects(d.Slides[2])[0])}", "Office 12, Quiet 10 52.8,24 854.4x78 66,28.75 828x104.38");
        Does("and for another", some, () => some.ApplyTheme(file, [some.Slides[2]]), d => $"{string.Join(", ", d.Masters.Select(m => $"{m.Name} {m.Layouts.Count}"))} {Place(d.Objects(d.Slides[2])[0])}", "Office 12, Quiet 10 52.8,24 854.4x78");
        Asks("Designs.Count", 2);
        Asks("Slides[2].Design.Name", "Quiet");
        Asks("Slides[4].Design.Name", "Office");
        Keep("themes-some", some);

        // What fills a place goes with it, what was moved stays.
        var full = PresentationDocument.New();
        uint Next(string layout)
        {
            var id = full.AddSlide(full.Slides.Count, layout);
            full.Placeholder(id, PlaceholderKind.Title)!.Text = layout;
            return id;
        }
        full.Placeholder(Next("Title and Content"), PlaceholderKind.Content)!.SetTable(3, 3);
        full.Placeholder(Next("Title and Content"), PlaceholderKind.Content)!.SetPicture(Small);
        full.Placeholder(Next("Picture and Text"), PlaceholderKind.Picture)!.SetPicture(Small);
        var table = full.Placeholder(Next("Title and Content"), PlaceholderKind.Content)!.SetTable(2, 2);
        full.Objects(full.Slides[^1]).First(o => o.Kind == SlideShapeKind.Table).Place(200, 300, 300, 80);
        full.Background(full.Slides[1]).Fill = StyleColor.FromTheme(2);
        string Filled(PresentationDocument d) => string.Join("; ", d.Slides.Skip(1).Select(s => string.Join(", ", d.Objects(s).Where(o => o.Kind != SlideShapeKind.Shape).Select(o => $"{o.Kind} {Place(o)}"))))
            + $" {d.HasBackground(d.Slides[1])} {d.Placeholder(d.Slides[3], PlaceholderKind.Picture) is { } held && held.Crop != PictureCrop.None}";
        Does("pictures and tables in another design", full, () => full.ApplyTheme(File.ReadAllBytes(Corpus("text-basic"))), Filled,
            "Table 66,143.75 828x87.6; Picture 478.87,314.31 2.25x1.5; Picture 408.13,77.75 486x383.75; Table 200,300 300x80 True True");
        Asks("Slides[2].Shapes[2].Left", 66);
        Asks("Slides[2].Shapes[2].Width", 828);
        Asks("Slides[5].Shapes[2].Left", 200);
        Asks("Slides[4].CustomLayout.Shapes.Count", 6);
        Keep("themes-full", full);

        // Slides of another size, and a theme file opened.
        var narrow = PresentationDocument.New(720, 540);
        Does("a wide design on narrow slides", narrow, () => narrow.ApplyTheme(file), d => $"{N(d.SlideSize.Width)} {Designed(d)}", "720 Quiet 9: Title Slide 63.36,120 547.2x170 63.36,308 547.2x90");
        var opened = PresentationDocument.Open(file);
        Is("themes: a theme file opened", "Quiet 9: Title Slide 84.48,120 729.6x170 84.48,308 729.6x90 008060 0", $"{Designed(opened)} {opened.Theme.Colors[4]:X6} {opened.Changes}");
        var folder = Directory.CreateTempSubdirectory("xlsxcheck").FullName;
        try
        {
            var path = Path.Combine(folder, "quiet.thmx");
            house.Save(path);
            Is("themes: saved by its name", "Quiet", PresentationDocument.Open(path).Masters[0].Name);
            using var sheets = Workbook.Create();
            sheets.ApplyTheme(File.ReadAllBytes(path));
            Is("themes: for a workbook", "Quiet Verdana", $"{sheets.Theme.Name} {sheets.Theme.BodyFont}");
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }
}
