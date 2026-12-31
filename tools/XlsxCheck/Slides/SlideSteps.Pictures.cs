using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Pictures, films and sounds.
public sealed partial class SlideSteps
{
    /// <summary>A picture of colored fields, so many pixels wide and high, with a number of dots to an inch (0 to say nothing).</summary>
    static byte[] Fields(int width, int height, int dots = 0)
    {
        var pixels = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                var (i, k, at) = (x * 6 / width, y * 4 / height, (y * width + x) * 4);
                (pixels[at], pixels[at + 1], pixels[at + 2], pixels[at + 3]) = ((byte)(40 * i + 20), (byte)(60 * k + 20), (byte)(200 - 30 * i), 255);
            }
        }
        var file = FreeSlate.Metafiles.Png.Encode(width, height, pixels);
        if (dots == 0)
            return file;
        // The number of dots stands in a piece of its own (pHYs) behind the head.
        var a = (uint)Math.Round(dots / 0.0254);
        byte[] piece = [(byte)'p', (byte)'H', (byte)'Y', (byte)'s', (byte)(a >> 24), (byte)(a >> 16), (byte)(a >> 8), (byte)a, (byte)(a >> 24), (byte)(a >> 16), (byte)(a >> 8), (byte)a, 1];
        var check = uint.MaxValue;
        foreach (var b in piece)
        {
            check ^= b;
            for (var bit = 0; bit < 8; bit++)
                check = (check & 1) != 0 ? check >> 1 ^ 0xEDB88320 : check >> 1;
        }
        check = ~check;
        return [.. file[..33], 0, 0, 0, 9, .. piece, (byte)(check >> 24), (byte)(check >> 16), (byte)(check >> 8), (byte)check, .. file[33..]];
    }

    static readonly byte[] Sign = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"200\" height=\"100\" viewBox=\"0 0 200 100\"><rect width=\"200\" height=\"100\" rx=\"12\" fill=\"#3366cc\"/><circle cx=\"50\" cy=\"50\" r=\"30\" fill=\"#ffcc00\"/></svg>"u8.ToArray();

    void Pictures()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape Last(PresentationDocument d, int slide = 1) => d.Objects(d.Slides[slide])[^1];
        var plain = Fields(300, 200);
        Does("a picture in the middle, as large as it is", deck, () => deck.AddPicture(slide, plain), d => Told(Last(d)) + $" {Last(d).Picture?.Length == plain.Length}", "Picture 'Picture 1' 367.5,195 225x150 True");
        Asks("Slides[2].Shapes[1].Type", 13);
        Asks("Slides[2].Shapes[1].Width", 225);
        Is("a picture of 300 dots to an inch", "144x96", Last(deck) is var _ && deck.AddPicture(slide, Fields(600, 400, 300), 10, 10) is var p ? $"{N(p.Width)}x{N(p.Height)}" : "");
        Is("one larger than the slide", "810x540", deck.AddPicture(slide, Fields(3000, 2000)) is var large ? $"{N(large.Width)}x{N(large.Height)}" : "");
        Last(deck).Delete();
        Is("one given its width", "60,300 120x80", deck.AddPicture(slide, plain, 60, 300, width: 120) is var narrow ? Place(narrow) : "");
        Does("a drawing", deck, () => deck.AddPicture(slide, Sign, 700, 20), d => Told(Last(d)) + $" {Last(d).Picture?.Length == Sign.Length}", "Picture 'Graphic 4' 700,20 150x75 True");
        Asks("Slides[2].Shapes[4].Type", 28);
        Refused<ArgumentException>("bytes that are no picture", () => deck.AddPicture(slide, [1, 2, 3, 4]));

        // Cutting off: what is left stays where it is.
        slide = deck.AddSlide(2, deck.Layouts[6].Part);
        var cut = deck.AddPicture(slide, plain, 100, 50, 300, 200);
        SlideShape It(PresentationDocument d, int number) => d.Objects(d.Slides[2])[number];
        Does("a tenth cut off at the left", deck, () => It(deck, 0).Crop = new PictureCrop(0.1, 0, 0, 0), d => $"{Place(It(d, 0))} {N(It(d, 0).Crop.Left)}", "130,50 270x200 0.1");
        Does("a quarter below, too", deck, () => It(deck, 0).Crop = new PictureCrop(0.1, 0, 0, 0.25), d => Place(It(d, 0)), "130,50 270x150");
        Does("the whole picture again", deck, () => It(deck, 0).Crop = PictureCrop.None, d => Place(It(d, 0)), "100,50 300x200");
        var turned = deck.AddPicture(slide, plain, 500, 300, 300, 200);
        turned.Rotation = 90;
        Does("cut off while it is turned", deck, () => It(deck, 1).Crop = new PictureCrop(0.13333, 0, 0, 0), d => Place(It(d, 1)), "520,320 260x200 turned 90");
        Asks("Slides[3].Shapes[2].PictureFormat.CropLeft", 30);
        Asks("Slides[3].Shapes[2].Left", 520);
        Asks("Slides[3].Shapes[2].Width", 260);
        Asks("Slides[3].Shapes[1].PictureFormat.CropBottom", 25);
        Refused<ArgumentOutOfRangeException>("nothing left of it", () => cut.Crop = new PictureCrop(0.5, 0, 0.5, 0));
        Does("another picture in its frame", deck, () => It(deck, 0).SetPicture(Fields(200, 200)), d => $"{Place(It(d, 0))} {N(It(d, 0).Crop.Top)} {N(It(d, 0).Crop.Bottom)}", "100,50 300x200 0.17 0.17");
        Does("cut to a shape", deck, () => It(deck, 0).Preset = "ellipse", d => It(d, 0).Preset ?? "", "ellipse");
        Asks("Slides[3].Shapes[1].AutoShapeType", 9);
        Is("the size it has itself", "150x150", It(deck, 0).OriginalSize is { } own ? $"{N(own.Width)}x{N(own.Height)}" : "");

        // Colors.
        slide = deck.AddSlide(3, deck.Layouts[6].Part);
        SlideShape Colored(PresentationDocument d, int number) => d.Objects(d.Slides[3])[number];
        for (var i = 0; i < 8; i++)
            deck.AddPicture(slide, plain, 30 + 230 * (i % 4), 40 + 170 * (i / 4), 210);
        string Look(PresentationDocument d, int number) => Colored(d, number).PictureLook is var l ? $"{N(l.Brightness)} {N(l.Contrast)} {l.Colors} {(l.Tint is { } tint ? $"{tint.Color.Index} {tint.Light}" : "-")} {N(l.Transparency)} {l.ClearColor:X6}" : "";
        Does("brighter with less contrast", deck, () => deck.Together(() => (Colored(deck, 1).PictureLook.Brightness, Colored(deck, 1).PictureLook.Contrast) = (0.7, 0.3)), d => Look(d, 1), "0.7 0.3 Own - 0 ");
        Asks("Slides[4].Shapes[2].PictureFormat.Brightness", 0.7);
        Asks("Slides[4].Shapes[2].PictureFormat.Contrast", 0.3);
        Does("in grays", deck, () => Colored(deck, 2).PictureLook.Colors = PictureColors.Grayscale, d => Look(d, 2), "0.5 0.5 Grayscale - 0 ");
        Asks("Slides[4].Shapes[3].PictureFormat.ColorType", 2);
        Does("in black and white", deck, () => Colored(deck, 3).PictureLook.Colors = PictureColors.BlackAndWhite, d => Look(d, 3), "0.5 0.5 BlackAndWhite - 0 ");
        Asks("Slides[4].Shapes[4].PictureFormat.ColorType", 3);
        Does("washed out", deck, () => Colored(deck, 4).PictureLook.Colors = PictureColors.Washout, d => Look(d, 4), "0.85 0.15 Washout - 0 ");
        Asks("Slides[4].Shapes[5].PictureFormat.ColorType", 4);
        Does("in shades of the second accent", deck, () => Colored(deck, 5).PictureLook.Tint = new PictureTint(StyleColor.FromTheme(5)), d => Look(d, 5), "0.5 0.5 Own 5 False 0 ");
        Does("in light shades of it", deck, () => Colored(deck, 6).PictureLook.Tint = new PictureTint(StyleColor.FromTheme(5), true), d => Look(d, 6), "0.5 0.5 Own 5 True 0 ");
        Does("half seen through, one color left out", deck, () => deck.Together(() => (Colored(deck, 7).PictureLook.Transparency, Colored(deck, 7).PictureLook.ClearColor) = (0.5, 0x1414C8)), d => Look(d, 7), "0.5 0.5 Own - 0.5 1414C8");
        Asks("Slides[4].Shapes[8].PictureFormat.TransparencyColor", 0xC81414);
        Is("a second of the same picture takes no room in the file", 1, Entries(deck, "ppt/media/").Count(n => n.EndsWith(".png", StringComparison.Ordinal) && Bytes(deck, n).Length == plain.Length));

        // Placeholders.
        slide = deck.AddSlide(4, deck.Layouts[1].Part);
        Does("a picture in the place for anything", deck, () => deck.Placeholder(deck.Slides[4], PlaceholderKind.Content)!.SetPicture(plain), d => Told(Last(d, 4)) + " " + Last(d, 4).Placeholder, "Picture 'Inhaltsplatzhalter 2' 367.5,240.06 225x150 Content");
        Asks("Slides[5].Shapes[2].Type", 14);
        Asks("Slides[5].Shapes[2].PlaceholderFormat.ContainedType", 13);
        Asks("Slides[5].Shapes[2].Left", 367.5);
        slide = deck.AddSlide(5, deck.Layouts[8].Part);
        Does("a picture that fills its place", deck, () => deck.Placeholder(deck.Slides[5], PlaceholderKind.Picture)!.SetPicture(Fields(200, 500)), d => deck.Objects(d.Slides[5]).Single(s => s.Kind == SlideShapeKind.Picture) is var s ? $"{Place(s)} {N(s.Crop.Top)}" : "", "408.13,77.75 486x383.75 0.34");
        Asks("Slides[6].Shapes[2].PictureFormat.CropTop", 128.28);
        Refused<InvalidOperationException>("a picture in the place of a title", () => deck.Placeholder(deck.Slides[5], PlaceholderKind.Title)!.SetPicture(plain));
        // Two slides name their pictures by the same number; the copy shows what it was made of.
        using (var two = PresentationDocument.Open(Corpus("text-basic")))
        {
            var (a, b) = (two.AddSlide(1, two.Layouts[6].Part), two.AddSlide(2, two.Layouts[6].Part));
            two.AddPicture(a, plain);
            var other = two.AddPicture(b, Sign);
            Is("a copy beside another picture", "True", (other.CopyTo(a).Picture?.AsSpan().SequenceEqual(Sign) ?? false).ToString());
        }
        Keep("pictures", deck);
    }

    static IEnumerable<string> Entries(PresentationDocument deck, string under)
    {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(deck.ToArray()));
        return [.. archive.Entries.Select(e => e.FullName).Where(n => n.StartsWith(under, StringComparison.Ordinal))];
    }

    static byte[] Bytes(PresentationDocument deck, string name)
    {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(deck.ToArray()));
        using var from = archive.GetEntry(name)!.Open();
        using var to = new MemoryStream();
        from.CopyTo(to);
        return to.ToArray();
    }

    void Media()
    {
        // A film and a sound of the test files.
        byte[] film, tone;
        using (var archive = System.IO.Compression.ZipFile.OpenRead(Corpus("media")))
        {
            byte[] Of(string name)
            {
                using var from = archive.GetEntry(name)!.Open();
                using var to = new MemoryStream();
                from.CopyTo(to);
                return to.ToArray();
            }
            (film, tone) = (Of("ppt/media/media1.mp4"), Of("ppt/media/media2.wav"));
        }
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape It(PresentationDocument d, int number, int slide = 1) => d.Objects(d.Slides[slide])[number];
        static string Says(SlideShape shape) => shape.Media is var m ? $"{shape.Kind} {Place(shape)} {N(m.Length ?? -1)} s {m.Start} {N(m.Volume)}{(m.Muted ? " muted" : "")}{(m.Loops ? " again" : "")}{(m.Rewinds ? " back" : "")}{(m.HiddenWhileStopped ? " hidden" : "")}{(m.FullScreen ? " full" : "")} over {m.Slides}" : "";
        Does("a film", deck, () => deck.AddVideo(slide, film, 50, 50), d => Says(It(d, 0)), "Video 50,50 240x135 4 s WhenClickedOn 0.8 over 1");
        Is("its file", film.Length, It(deck, 0).Media.File?.Length ?? 0);
        Asks("Slides[2].Shapes[1].MediaType", 3);
        Asks("Slides[2].Shapes[1].MediaFormat.Length", 4000);
        Does("a sound", deck, () => deck.AddAudio(slide, tone, 500, 400), d => Says(It(d, 1)), "Audio 500,400 48x48 2 s WhenClickedOn 0.8 over 1");
        Asks("Slides[2].Shapes[2].MediaType", 2);
        Asks("Slides[2].Shapes[2].MediaFormat.Length", 2000);
        Asks("Slides[2].TimeLine.InteractiveSequences.Count", 2);
        Asks("Slides[2].TimeLine.MainSequence.Count", 0);

        slide = deck.AddSlide(2, deck.Layouts[6].Part);
        deck.AddVideo(slide, film, 50, 50, poster: Fields(320, 180));
        deck.AddAudio(slide, tone, 500, 400);
        Does("quieter, again and again, on the whole screen", deck, () => deck.Together(() =>
        {
            var media = It(deck, 0, 2).Media;
            (media.Volume, media.Loops, media.Rewinds, media.HiddenWhileStopped, media.FullScreen) = (0.3, true, true, true, true);
        }), d => Says(It(d, 0, 2)), "Video 50,50 240x135 4 s WhenClickedOn 0.3 again back hidden full over 1");
        Asks("Slides[3].Shapes[1].MediaFormat.Volume", 0.3);
        Asks("Slides[3].Shapes[1].AnimationSettings.PlaySettings.LoopUntilStopped", -1);
        Asks("Slides[3].Shapes[1].AnimationSettings.PlaySettings.RewindMovie", -1);
        Asks("Slides[3].Shapes[1].AnimationSettings.PlaySettings.HideWhileNotPlaying", -1);
        Does("cut and faded", deck, () => deck.Together(() =>
        {
            var media = It(deck, 0, 2).Media;
            (media.TrimStart, media.TrimEnd, media.FadeIn, media.FadeOut) = (0.5, 1.5, 0.2, 0.3);
        }), d => It(d, 0, 2).Media is var m ? $"{N(m.TrimStart)} {N(m.TrimEnd)} {N(m.FadeIn)} {N(m.FadeOut)}" : "", "0.5 1.5 0.2 0.3");
        Asks("Slides[3].Shapes[1].MediaFormat.StartPoint", 500);
        Asks("Slides[3].Shapes[1].MediaFormat.EndPoint", 2500);
        Asks("Slides[3].Shapes[1].MediaFormat.FadeInDuration", 200);
        Asks("Slides[3].Shapes[1].MediaFormat.FadeOutDuration", 300);
        Does("bookmarks", deck, () => deck.Together(() =>
        {
            It(deck, 0, 2).Media.AddBookmark("two", 2);
            It(deck, 0, 2).Media.AddBookmark("one", 1);
        }), d => string.Join(' ', It(d, 0, 2).Media.Bookmarks), "(one, 1) (two, 2)");
        Asks("Slides[3].Shapes[1].MediaFormat.MediaBookmarks.Count", 2);
        Asks("Slides[3].Shapes[1].MediaFormat.MediaBookmarks[1].Name", "one");
        Does("the sound with the slide, over all that follow", deck, () => deck.Together(() => (It(deck, 1, 2).Media.Start, It(deck, 1, 2).Media.Slides) = (MediaStart.Automatically, 999)), d => Says(It(d, 1, 2)), "Audio 500,400 48x48 2 s Automatically 0.8 over 999");
        Asks("Slides[3].TimeLine.MainSequence.Count", 2);
        Asks("Slides[3].TimeLine.MainSequence[1].EffectType", 83);
        Asks("Slides[3].TimeLine.MainSequence[1].Timing.TriggerType", 3);
        Asks("Slides[3].Shapes[2].AnimationSettings.PlaySettings.StopAfterSlides", 999);
        Does("the film with a click", deck, () => It(deck, 0, 2).Media.Start = MediaStart.OnClick, d => $"{It(d, 0, 2).Media.Start} {It(d, 1, 2).Media.Start}", "OnClick Automatically");
        Asks("Slides[3].TimeLine.MainSequence[2].Timing.TriggerType", 1);
        Does("the film no longer with one", deck, () => It(deck, 0, 2).Media.Start = MediaStart.WhenClickedOn, d => $"{It(d, 0, 2).Media.Start} {It(d, 1, 2).Media.Start}", "WhenClickedOn Automatically");
        It(deck, 0, 2).Media.Start = MediaStart.OnClick;
        Does("a film taken away", deck, () => It(deck, 0).Delete(), d => Tree(d.Objects(d.Slides[1])), "Audio 2");
        Is("its file, which another slide shows, stays", 1, Entries(deck, "ppt/media/").Count(n => n.EndsWith(".mp4", StringComparison.Ordinal)));
        deck.Undo();
        Refused<ArgumentException>("a sound that is none", () => deck.AddAudio(slide, Small));
        Keep("media", deck);
    }
}
