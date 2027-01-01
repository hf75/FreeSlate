using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Custom shows and how a presentation is shown.
public sealed partial class SlideSteps
{
    /// <summary>The custom shows with the numbers of their slides.</summary>
    static string Shows(PresentationDocument deck)
    {
        var ids = deck.Slides.Select(s => s.Id).ToList();
        return string.Join("; ", deck.CustomShows.Select(s => $"{s.Name}: {string.Join(' ', s.Slides.Select(id => ids.IndexOf(id) + 1))}"));
    }

    static string Shown(PresentationDocument deck)
    {
        var show = deck.Show;
        return $"{show.Kind}{(show.Loops ? " loops" : "")}{(show.Narration ? "" : " silent")}{(show.Animations ? "" : " still")}{(show.Timings ? "" : " by hand")} {(show.CustomShow is { } custom ? $"'{custom}'" : show.First is { } first ? $"{first}-{show.Last}" : "all")}"
            + $" pen {Color(show.PenColor)} laser {Color(show.LaserColor)}{(show.MediaControls ? "" : " no controls")}";
    }

    static string Starts(SlideShape shape) => shape.Link is { } link ? $"{link.Kind} {link.Target}{(link.Returns ? " and back" : "")}" : "none";

    /// <summary>The file without one of its parts, and without the relationship and the content type that name it.</summary>
    static byte[] Without(byte[] file, string part)
    {
        var made = new MemoryStream();
        using (var from = new ZipArchive(new MemoryStream(file)))
        using (var to = new ZipArchive(made, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in from.Entries.Where(e => e.FullName != part))
            {
                using var read = new StreamReader(entry.Open(), Encoding.Latin1);
                var text = read.ReadToEnd();
                var name = part[(part.LastIndexOf('/') + 1)..];
                if (entry.FullName.EndsWith(".rels", StringComparison.Ordinal) || entry.FullName == "[Content_Types].xml")
                    text = System.Text.RegularExpressions.Regex.Replace(text, $"<(Relationship|Override) [^>]*{System.Text.RegularExpressions.Regex.Escape(name)}\"[^>]*/>", "");
                using var write = new StreamWriter(to.CreateEntry(entry.FullName).Open(), Encoding.Latin1);
                write.Write(text);
            }
        }
        return made.ToArray();
    }

    void CustomShowsAndSettings()
    {
        var deck = PresentationDocument.New();
        for (var i = 0; i < 4; i++)
            deck.AddSlide(deck.Slides.Count, deck.Layouts[1]);
        var ids = deck.Slides.Select(s => s.Id).ToList();
        Is("no custom shows", "", Shows(deck));
        Does("a custom show", deck, () => deck.SetCustomShow("Short", [ids[0], ids[2], ids[0]]), Shows, "Short: 1 3 1");
        Does("a second one", deck, () => deck.SetCustomShow("Long & more", [ids[1], ids[3]]), Shows, "Short: 1 3 1; Long & more: 2 4");
        Does("a third one", deck, () => deck.SetCustomShow("Empty", []), Shows, "Short: 1 3 1; Long & more: 2 4; Empty: ");
        Does("other slides for a show", deck, () => deck.SetCustomShow("short", [ids[4]]), Shows, "short: 5; Long & more: 2 4; Empty: ");
        Refused<ArgumentException>("a show without a name", () => deck.SetCustomShow("", [ids[0]]));
        Refused<ArgumentException>("a show with 32 letters", () => deck.SetCustomShow(new string('x', 32), [ids[0]]));
        Refused<ArgumentException>("a show of a slide that is not there", () => deck.SetCustomShow("Gone", [99999]));
        Refused<InvalidOperationException>("the name of another show", () => deck.RenameCustomShow("Empty", "SHORT"));
        Refused<ArgumentException>("a show that is not there renamed", () => deck.RenameCustomShow("Gone", "Here"));

        // Links to them.
        var (to, away) = (deck.AddShape(ids[0], "rect", 10, 10, 60, 30), deck.AddShape(ids[0], "ellipse", 80, 10, 60, 30));
        to.Name = "To";
        away.Name = "Away";
        Does("a link to a custom show", deck, () => to.Link = SlideLink.ToShow("Long & more", returns: true), d => Starts(At(d, 0, "To")), "CustomShow Long & more and back");
        Does("a link that does not come back", deck, () => away.Link = SlideLink.ToShow("SHORT"), d => Starts(At(d, 0, "Away")), "CustomShow short");
        Refused<ArgumentException>("a link to a show that is not there", () => to.Link = SlideLink.ToShow("Gone"));
        Does("a show renamed", deck, () => deck.RenameCustomShow("Long & more", "Long"), d => Shows(d) + " | " + Starts(At(d, 0, "To")), "short: 5; Long: 2 4; Empty:  | CustomShow Long and back");

        // How it is shown.
        Is("shown as usual", "Speaker all pen none laser none", Shown(deck));
        Does("a custom show shown", deck, () => deck.Show = deck.Show with { CustomShow = "LONG" }, Shown, "Speaker 'Long' pen none laser none");
        Does("the first show deleted", deck, () => deck.DeleteCustomShow("Short"), d => $"{Shows(d)} | {Starts(At(d, 0, "To"))} | {Starts(At(d, 0, "Away"))} | {Shown(d)}", "Long: 2 4; Empty:  | CustomShow Long and back | none | Speaker 'Long' pen none laser none");
        Asks("SlideShowSettings.NamedSlideShows.Count", 2);
        Asks("SlideShowSettings.NamedSlideShows[1].Name", "Long");
        Asks("SlideShowSettings.NamedSlideShows[1].Count", 2);
        Asks("SlideShowSettings.NamedSlideShows[2].Count", 0);
        Asks("SlideShowSettings.RangeType", 3);
        Asks("SlideShowSettings.SlideShowName", "Long");
        Asks("""Slides[1].Shapes["To"].ActionSettings[1].Action""", 10);
        Asks("""Slides[1].Shapes["To"].ActionSettings[1].SlideShowName""", "Long");
        Asks("""Slides[1].Shapes["To"].ActionSettings[1].ShowAndReturn""", -1);
        Asks("""Slides[1].Shapes["Away"].ActionSettings[1].Action""", 0);
        Keep("shows", deck);

        // A slide that goes leaves the shows, others put in from another presentation start the shows here of the same name.
        Does("a slide of a show deleted", deck, () => deck.DeleteSlide(ids[3]), d => Shows(d), "Long: 2; Empty: ");
        using (var other = PresentationDocument.New())
        {
            other.SetCustomShow("Other", [other.Slides[0].Id]);
            other.SetCustomShow("long", [other.Slides[0].Id]);
            other.SetCustomShow("Gone", [other.Slides[0].Id]);
            var (a, b) = (other.AddShape(other.Slides[0].Id, "rect", 10, 10, 60, 30), other.AddShape(other.Slides[0].Id, "rect", 80, 10, 60, 30));
            (a.Name, b.Name) = ("Known", "Unknown");
            (a.Link, b.Link) = (SlideLink.ToShow("long", returns: true), SlideLink.ToShow("Gone"));
            Does("slides with links to shows put in", deck, () => deck.InsertSlides(deck.Slides.Count, other), d => $"{Starts(At(d, d.Slides.Count - 1, "Known"))} | {Starts(At(d, d.Slides.Count - 1, "Unknown"))}", "CustomShow Long and back | none");
            Does("a shape with a link to a show copied from another presentation", deck, () => a.CopyTo(deck, ids[1]), d => Starts(d.Objects(d.Slides[1].Id)[^1]), "CustomShow Long and back");
        }
        Does("the show that is shown deleted", deck, () => deck.DeleteCustomShow("Long"), d => $"{Shows(d)} | {Starts(At(d, 0, "To"))} | {Shown(d)}", "Empty:  | none | Speaker all pen none laser none");
        Does("the last show deleted", deck, () => deck.DeleteCustomShow("Empty"), Shows, "");
        Asks("SlideShowSettings.NamedSlideShows.Count", 0);
        Asks("SlideShowSettings.RangeType", 1);
        Keep("shows-none", deck);

        // The settings one after the other.
        Does("a show that loops", deck, () => deck.Show = deck.Show with { Loops = true }, Shown, "Speaker loops all pen none laser none");
        Does("a silent show without animations, by hand", deck, () => deck.Show = deck.Show with { Narration = false, Animations = false, Timings = false }, Shown, "Speaker loops silent still by hand all pen none laser none");
        Does("some slides", deck, () => deck.Show = deck.Show with { First = 2, Last = 3 }, Shown, "Speaker loops silent still by hand 2-3 pen none laser none");
        Does("colors of the pen and the laser pointer", deck, () => deck.Show = deck.Show with { PenColor = StyleColor.FromRgb(0x0000FF), LaserColor = StyleColor.FromRgb(0x00FF00) }, Shown, "Speaker loops silent still by hand 2-3 pen 0000FF laser 00FF00");
        Asks("SlideShowSettings.ShowType", 1);
        Asks("SlideShowSettings.LoopUntilStopped", -1);
        Asks("SlideShowSettings.ShowWithNarration", 0);
        Asks("SlideShowSettings.ShowWithAnimation", 0);
        Asks("SlideShowSettings.AdvanceMode", 1);
        Asks("SlideShowSettings.RangeType", 2);
        Asks("SlideShowSettings.StartingSlide", 2);
        Asks("SlideShowSettings.EndingSlide", 3);
        Asks("SlideShowSettings.PointerColor.RGB", 0xFF0000);
        Asks("SlideShowSettings.ShowMediaControls", -1);
        Keep("shows-settings", deck);
        Does("in a window", deck, () => deck.Show = deck.Show with { Kind = SlideShowKind.Window, MediaControls = false }, Shown, "Window loops silent still by hand 2-3 pen 0000FF laser 00FF00 no controls");
        Asks("SlideShowSettings.ShowType", 2);
        Asks("SlideShowSettings.ShowMediaControls", 0);
        Keep("shows-window", deck);
        Does("at a kiosk, from the second slide on", deck, () => deck.Show = deck.Show with { Kind = SlideShowKind.Kiosk, Loops = false, Last = null, Narration = true }, Shown, $"Kiosk still by hand 2-{deck.Slides.Count} pen 0000FF laser 00FF00 no controls");
        Asks("SlideShowSettings.ShowType", 3);
        Asks("SlideShowSettings.LoopUntilStopped", 0);
        Asks("SlideShowSettings.ShowWithNarration", -1);
        Asks("SlideShowSettings.EndingSlide", deck.Slides.Count);
        Keep("shows-kiosk", deck);
        Does("as usual again", deck, () => deck.Show = new SlideShowSettings(), Shown, "Speaker all pen none laser none");
        var versions = deck.Changes;
        deck.Show = new SlideShowSettings();
        Is("the same settings again", 0, deck.Changes - versions);
        Refused<ArgumentException>("slides beyond the last", () => deck.Show = deck.Show with { First = 1, Last = 99 });
        Refused<ArgumentException>("the last before the first", () => deck.Show = deck.Show with { First = 3, Last = 2 });
        Refused<ArgumentException>("a custom show that is not there shown", () => deck.Show = deck.Show with { CustomShow = "Gone" });

        // A file that says nothing of it, and one PowerPoint wrote.
        using var bare = PresentationDocument.Open(Without(PresentationDocument.New().ToArray(), "ppt/presProps.xml"));
        Is("a file without settings", "Speaker all pen none laser none", Shown(bare));
        Does("settings for a file without", bare, () => bare.Show = bare.Show with { Timings = false }, Shown, "Speaker by hand all pen none laser none");
        Asks("SlideShowSettings.AdvanceMode", 1);
        Keep("shows-bare", bare);
        using var theirs = PresentationDocument.Open(Corpus("presentation"));
        Is("PowerPoint's own shows", "Short version: 1 3", Shows(theirs));
    }
}
