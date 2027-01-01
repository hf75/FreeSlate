using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Fills, lines, effects, styles and the text's room.
public sealed partial class SlideSteps
{
    /// <summary>A picture of three by two pixels: red, green, blue over white, black, half seen.</summary>
    static readonly byte[] Small = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAMAAAACCAYAAACddGYaAAAAHUlEQVR4nBXGMREAAAgAIaIbxabvOYHIelLlN+YAnwkMlrUEvIkAAAAASUVORK5CYII=");

    void Looks()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape It(PresentationDocument d, int number) => d.Objects(d.Slides[1])[number];
        SlideShape New(string preset, int across, int down, string? text = null) => deck.AddShape(slide, preset, 40 + 180 * across, 40 + 120 * down, 140, 90, text);

        New("rect", 0, 0);
        Does("filled in a color", deck, () => It(deck, 0).Look.Fill = StyleColor.FromRgb(0xC04000), d => Color(It(d, 0).Look.Fill), "C04000");
        Does("half seen through", deck, () => It(deck, 0).Look.Transparency = 0.5, d => N(It(d, 0).Look.Transparency), "0.5");
        Does("a line of its own", deck, () => deck.Together(() =>
        {
            var look = It(deck, 0).Look;
            (look.LineColor, look.LineWidth, look.LineDash, look.LineCompound) = (StyleColor.FromTheme(5, 0.4), 6, LineDash.Dash, LineCompound.ThinThick);
        }), d => It(d, 0).Look is var l ? $"{Color(l.LineColor)} {N(l.LineWidth)} {l.LineDash} {l.LineCompound}" : "", "theme 5 0.4 6 Dash ThinThick");
        Asks("Slides[2].Shapes[1].Fill.ForeColor.RGB", 0x0040C0);
        Asks("Slides[2].Shapes[1].Fill.Transparency", 0.5);
        Asks("Slides[2].Shapes[1].Line.Weight", 6);
        Asks("Slides[2].Shapes[1].Line.DashStyle", 4);
        Asks("Slides[2].Shapes[1].Line.Style", 3);
        Asks("Slides[2].Shapes[1].Line.ForeColor.ObjectThemeColor", 6);
        Asks("Slides[2].Shapes[1].Line.ForeColor.Brightness", 0.4);

        New("ellipse", 1, 0);
        Does("a gradient", deck, () => It(deck, 1).Look.Gradient = new GradientFill { Degree = 90, Stops = [new GradientStop(0, StyleColor.FromRgb(0xFFFF00)), new GradientStop(1, StyleColor.FromTheme(4))] },
            d => It(d, 1).Look.Gradient is { } g ? $"{N(g.Degree)} {string.Join(' ', g.Stops.Select(s => N(s.Position) + "=" + Color(s.Color)))}" : "none", "90 0=FFFF00 1=theme 4");
        Asks("Slides[2].Shapes[2].Fill.Type", 3);
        Asks("Slides[2].Shapes[2].Fill.GradientAngle", 90);
        Asks("Slides[2].Shapes[2].Fill.GradientStops.Count", 2);

        New("rect", 2, 0);
        Does("a pattern", deck, () => It(deck, 2).Look.Pattern = new PatternFill(ShapePattern.Trellis, StyleColor.FromTheme(8), StyleColor.FromTheme(0)), d => It(d, 2).Look.Pattern is { } p ? $"{p.Pattern} {Color(p.Foreground)} {Color(p.Background)}" : "none", "Trellis theme 8 theme 0");
        Asks("Slides[2].Shapes[3].Fill.Pattern", 18);

        New("hexagon", 3, 0);
        Does("a picture inside", deck, () => It(deck, 3).Look.SetPicture(Small), d => (It(d, 3).Look.Picture?.Length ?? 0).ToString(), Small.Length.ToString());
        Asks("Slides[2].Shapes[4].Fill.Type", 6);
        New("rect", 4, 0);
        Does("no fill", deck, () => It(deck, 4).Look.Filled = false, d => It(d, 4).Look.Filled.ToString(), "False");
        Asks("Slides[2].Shapes[5].Fill.Visible", 0);

        deck.AddLine(slide, 50, 180, 180, 220);
        Does("ends of a line", deck, () => deck.Together(() => (It(deck, 5).Look.LineBegin, It(deck, 5).Look.LineEnd) = (new LineHead(LineHeadKind.Oval, 1, 1), new LineHead(LineHeadKind.Stealth, 3, 3))),
            d => $"{It(d, 5).Look.LineBegin.Kind} {It(d, 5).Look.LineEnd}", "Oval LineHead { Kind = Stealth, Width = 3, Length = 3 }");
        Asks("Slides[2].Shapes[6].Line.BeginArrowheadStyle", 6);
        Asks("Slides[2].Shapes[6].Line.BeginArrowheadLength", 1);
        Asks("Slides[2].Shapes[6].Line.EndArrowheadStyle", 4);
        Asks("Slides[2].Shapes[6].Line.EndArrowheadWidth", 3);

        New("rect", 1, 1);
        Does("a shadow", deck, () => It(deck, 6).Look.Shadow = new ShapeShadow { Blur = 6, Distance = 8, Direction = 90, Transparency = 0.3, Color = StyleColor.FromRgb(0x800000) },
            d => It(d, 6).Look.Shadow is { } s ? $"{N(s.Blur)} {N(s.Distance)} {N(s.Direction)} {N(s.Transparency)} {Color(s.Color)} {s.Inner}" : "none", "6 8 90 0.3 800000 False");
        Asks("Slides[2].Shapes[7].Shadow.Visible", -1);
        Asks("Slides[2].Shapes[7].Shadow.Blur", 6);
        Asks("Slides[2].Shapes[7].Shadow.OffsetY", 8);
        Asks("Slides[2].Shapes[7].Shadow.Transparency", 0.3);
        Asks("Slides[2].Shapes[7].Shadow.ForeColor.RGB", 0x000080);
        New("rect", 2, 1);
        Does("a shadow within", deck, () => It(deck, 7).Look.SetShadow(35), d => $"{It(d, 7).Look.ShadowNumber} {It(d, 7).Look.Shadow?.Inner}", "35 True");
        Asks("Slides[2].Shapes[8].Shadow.Style", 1);
        New("ellipse", 3, 1);
        Does("a glow", deck, () => It(deck, 8).Look.Glow = new ShapeGlow(StyleColor.FromTheme(5), 11), d => It(d, 8).Look.Glow is { } g ? $"{Color(g.Color)} {N(g.Radius)} {N(g.Transparency)}" : "none", "theme 5 11 0.6");
        Asks("Slides[2].Shapes[9].Glow.Radius", 11);
        Asks("Slides[2].Shapes[9].Glow.Color.ObjectThemeColor", 6);
        Asks("Slides[2].Shapes[9].Glow.Transparency", 0.6);
        New("rect", 4, 1);
        Does("soft edges", deck, () => It(deck, 9).Look.SoftEdge = 10, d => N(It(d, 9).Look.SoftEdge), "10");
        Asks("Slides[2].Shapes[10].SoftEdge.Radius", 10);
        New("roundRect", 0, 2, "Reflected");
        Does("a reflection", deck, () => It(deck, 10).Look.Reflection = new ShapeReflection(0.5, 0.4, 4), d => It(d, 10).Look.Reflection is { } r ? $"{N(r.Size)} {N(r.Transparency)} {N(r.Distance)} {N(r.Blur)}" : "none", "0.5 0.4 4 0.5");
        Asks("Slides[2].Shapes[11].Reflection.Size", 50);
        Asks("Slides[2].Shapes[11].Reflection.Transparency", 0.4);
        Asks("Slides[2].Shapes[11].Reflection.Offset", 4);
        New("rect", 1, 2);
        Does("a reflection by its number", deck, () => It(deck, 11).Look.SetReflection(4), d => N(It(d, 11).Look.Reflection?.Distance ?? -1), "4");
        Asks("Slides[2].Shapes[12].Reflection.Type", 4);
        Does("and none", deck, () => It(deck, 11).Look.Reflection = null, d => (It(d, 11).Look.Reflection == null).ToString(), "True");
        deck.Undo();

        New("rect", 2, 2, "Styled");
        Is("the style of a new shape", 9, It(deck, 12).Style);
        Does("a style by its number", deck, () => It(deck, 12).Style = 38, d => $"{It(d, 12).Style} {It(d, 12).Look.Shadow != null}", "38 True");
        Does("the style's shadow taken away", deck, () => It(deck, 12).Look.Shadow = null, d => $"{It(d, 12).Look.Shadow != null}", "False");
        Asks("Slides[2].Shapes[13].Shadow.Visible", 0);
        Does("a line's style", deck, () => It(deck, 5).Style = 10010, d => $"{It(d, 5).Style} {It(d, 5).Look.LineEnd.Kind}", "10010 None");
        Asks("Slides[2].Shapes[6].ShapeStyle", 10010);
        questions.RemoveAll(q => q.Path.StartsWith("Slides[2].Shapes[6].Line", StringComparison.Ordinal));

        New("roundRect", 3, 2);
        Is("the corners of a new one", "0.16667", string.Join(' ', It(deck, 13).Adjustments.Select(a => Math.Round(a, 5).ToString(System.Globalization.CultureInfo.InvariantCulture))));
        Does("rounder corners", deck, () => It(deck, 13).Adjust(0, 0.4), d => N(It(d, 13).Adjustments[0]), "0.4");
        Asks("Slides[2].Shapes[14].Adjustments.Item(1)", 0.4);
        Does("another outline", deck, () => It(deck, 13).Preset = "chevron", d => $"{It(d, 13).Preset} {N(It(d, 13).Adjustments[0])}", "chevron 0.5");
        Asks("Slides[2].Shapes[14].AutoShapeType", 52);
        questions.RemoveAll(q => q.Path.Contains("Adjustments", StringComparison.Ordinal));
        Asks("Slides[2].Shapes[14].Adjustments.Item(1)", 0.5);
        Keep("looks", deck);

        // What nothing gives a fill or a line has none until it gets one.
        string Bare(SlideShape shape) => $"{shape.Look.Filled} {Color(shape.Look.Fill)} {shape.Look.Lined} {Color(shape.Look.LineColor)} {N(shape.Look.LineWidth)}";
        var bare = deck.AddSlide(2, deck.Layouts[1].Part);
        var box = deck.AddTextBox(bare, 40, 400, 200, 30, "A text box").Name;
        SlideShape Title(PresentationDocument d) => d.Objects(d.Slides[2])[0];
        Is("a title and a text box", "False none False none 0.75 | False none False none 0.75", Bare(Title(deck)) + " | " + Bare(At(deck, 2, box)));
        Does("a title's fill turned on", deck, () => Title(deck).Look.Filled = true, d => Bare(Title(d)), "True BBE0E3 False none 0.75");
        Does("and its line", deck, () => Title(deck).Look.Lined = true, d => Bare(Title(d)), "True BBE0E3 True 000000 0.75");
        Does("a width for a line that is none", deck, () => At(deck, 2, box).Look.LineWidth = 3, d => Bare(At(d, 2, box)), "False none True theme 1 3");
        Does("a dash for another", deck, () => deck.Objects(bare)[1].Look.LineDash = LineDash.Dash, d => Bare(d.Objects(d.Slides[2])[1]), "False none True theme 1 0.75");
        Asks("Slides[3].Shapes[1].Fill.ForeColor.RGB", 0xE3E0BB);
        Asks("Slides[3].Shapes[1].Line.Visible", -1);
        Asks("Slides[3].Shapes[2].Line.DashStyle", 4);
        Asks("Slides[3].Shapes[2].Fill.Visible", 0);
        Asks("Slides[3].Shapes[3].Line.Weight", 3);
        Asks("Slides[3].Shapes[3].Line.ForeColor.ObjectThemeColor", 13);
        Keep("looks-bare", deck);

        Refused<InvalidOperationException>("a style for a line that is one of shapes", () => It(deck, 5).Style = 5);
        Refused<ArgumentOutOfRangeException>("a style nobody has", () => It(deck, 0).Style = 78);
        Refused<ArgumentOutOfRangeException>("a line too wide", () => It(deck, 0).Look.LineWidth = 2000);
        Refused<ArgumentException>("no picture", () => It(deck, 0).Look.SetPicture([1, 2, 3]));
        Refused<InvalidOperationException>("a connector that is a star", () => It(deck, 5).Preset = "star5");
        // A picture nothing shows any more leaves the file.
        Does("the picture replaced by a color", deck, () => It(deck, 3).Look.Fill = StyleColor.FromRgb(0x112233), d => Color(It(d, 3).Look.Fill), "112233");
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(deck.ToArray()));
        Is("the picture's part stays or goes with its last use", false, archive.Entries.Any(e => e.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)));
    }

    void Rooms()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[1].Part);
        const string words = "One two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen twenty";
        SlideShape It(PresentationDocument d, string name) => At(d, 1, name);
        string Said(SlideShape s) => s.Room is var r ? $"({N(r.Margins.Left)}, {N(r.Margins.Top)}, {N(r.Margins.Right)}, {N(r.Margins.Bottom)}) {r.Anchor}{(r.Centered ? " centered" : "")}{(r.Wraps ? "" : " unwrapped")} {r.Fitting} {r.Columns}/{N(r.ColumnSpace)} {r.Way}" : "";

        var title = deck.Placeholder(slide, PlaceholderKind.Title)!;
        Is("a title's room is that of its master", "(7.2, 3.6, 7.2, 3.6) Middle ShrinkText 1/0 Horizontal", Said(title));
        var box = deck.AddShape(slide, "rect", 60, 150, 200, 120, words);
        Is("a new shape's room", "(7.2, 3.6, 7.2, 3.6) Middle None 1/0 Horizontal", Said(box));
        Does("margins", deck, () => box.Room.Margins = (20, 10, 5, 0), d => Said(It(d, box.Name)), "(20, 10, 5, 0) Middle None 1/0 Horizontal");
        Does("at the bottom", deck, () => box.Room.Anchor = TextAnchor.Bottom, d => Said(It(d, box.Name)), "(20, 10, 5, 0) Bottom None 1/0 Horizontal");
        Does("two columns", deck, () => deck.Together(() => (box.Room.Columns, box.Room.ColumnSpace) = (2, 12)), d => Said(It(d, box.Name)), "(20, 10, 5, 0) Bottom None 2/12 Horizontal");
        Asks($"Slides[2].Shapes[\"{box.Name}\"].TextFrame2.MarginLeft", 20);
        Asks($"Slides[2].Shapes[\"{box.Name}\"].TextFrame2.MarginBottom", 0);
        Asks($"Slides[2].Shapes[\"{box.Name}\"].TextFrame2.VerticalAnchor", 4);
        Asks($"Slides[2].Shapes[\"{box.Name}\"].TextFrame2.Column.Number", 2);
        Asks($"Slides[2].Shapes[\"{box.Name}\"].TextFrame2.Column.Spacing", 12);

        var tall = deck.AddShape(slide, "rect", 300, 150, 150, 40, words);
        Does("a shape as high as its text", deck, () => tall.Room.Fitting = TextFitting.ResizeShape, d => $"{It(d, tall.Name).Room.Fitting} {It(d, tall.Name).Height > 100}", "ResizeShape True");
        Asks($"Slides[2].Shapes[\"{tall.Name}\"].TextFrame2.AutoSize", 1);
        var small = deck.AddShape(slide, "rect", 480, 150, 150, 60, words);
        Does("text as small as its shape", deck, () => small.Room.Fitting = TextFitting.ShrinkText, d => $"{It(d, small.Name).Room.Fitting} {N(It(d, small.Name).Height)}", "ShrinkText 60");
        Asks($"Slides[2].Shapes[\"{small.Name}\"].TextFrame2.AutoSize", 2);
        var down = deck.AddShape(slide, "rect", 660, 150, 80, 150, "lines that run down");
        Does("lines that run down", deck, () => down.Room.Way = TextWay.Down, d => It(d, down.Name).Room.Way.ToString(), "Down");
        Asks($"Slides[2].Shapes[\"{down.Name}\"].TextFrame2.Orientation", 3);
        var loose = deck.AddShape(slide, "rect", 660, 330, 80, 60, "a line that is not broken");
        Does("not broken", deck, () => deck.Together(() => (loose.Room.Wraps, loose.Room.Centered) = (false, true)), d => $"{It(d, loose.Name).Room.Wraps} {It(d, loose.Name).Room.Centered}", "False True");
        Asks($"Slides[2].Shapes[\"{loose.Name}\"].TextFrame2.WordWrap", 0);
        Asks($"Slides[2].Shapes[\"{loose.Name}\"].TextFrame2.HorizontalAnchor", 2);
        var bent = deck.AddShape(slide, "rect", 60, 330, 200, 100, "bent");
        Does("bent", deck, () => bent.Room.Warp = "textArchUp", d => It(d, bent.Name).Room.Warp ?? "", "textArchUp");
        Asks($"Slides[2].Shapes[\"{bent.Name}\"].TextFrame2.WarpFormat", 0);
        Keep("rooms", deck);
        Refused<ArgumentException>("bent as nothing is", () => bent.Room.Warp = "textBlob");
        Refused<ArgumentOutOfRangeException>("seventeen columns", () => bent.Room.Columns = 17);
        Refused<InvalidOperationException>("room in a line", () => _ = deck.AddLine(slide, 0, 0, 10, 10).Room);
    }
}
