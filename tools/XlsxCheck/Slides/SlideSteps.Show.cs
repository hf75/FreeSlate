using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// What a show does: how the slides follow one another and what moves on them.
public sealed partial class SlideSteps
{
    // What the Animation Painter does (measured): effects of parts and paragraphs become one of the whole, what plays is left out.
    void Painted()
    {
        using var deck = PresentationDocument.Open(Corpus("animations-charts"));
        var (slide, diagram) = (deck.Slides[^1].Id, deck.Objects(deck.Slides[^1].Id).First(s => s.Kind is SlideShapeKind.SmartArt or SlideShapeKind.Chart));
        var text = deck.AddTextBox(slide, 500, 20, 200, 90, "One\nTwo\nThree");
        var chart = deck.AddChart(slide, FreeSlate.Xlsx.ChartKind.Pie, new object?[,] { { null, "A" }, { "a", 1 }, { "b", 2 } }, 500, 120, 200, 150);
        var table = deck.AddTable(slide, 2, 2, 500, 300, 200);
        text.AddEffectByParagraph(SlideEffectKind.Fade);
        string Of(PresentationDocument d, SlideShape shape) => string.Join(", ", d.Shape(slide, shape.Id).Effects.Select(e => $"{e.Kind} {e.Start}{(e.Paragraph != null ? " in parts" : "")}"));
        Is("by paragraphs", "Fade OnClick in parts, Fade OnClick in parts, Fade OnClick in parts", Of(deck, text));
        Is("in parts", true, diagram.Effects.Count > 3);
        var (kind, start) = (diagram.Effects[0].Kind, diagram.Effects[0].Start);
        Does("effects of paragraphs for a table", deck, () => text.CopyEffectsTo(table), d => Of(d, table), "Fade OnClick");
        Does("effects of parts for a chart", deck, () => diagram.CopyEffectsTo(chart), d => Of(d, chart), $"{kind} {start}");
        Does("effects of parts for a text", deck, () => diagram.CopyEffectsTo(text), d => Of(d, text), $"{kind} {start}");
        Asks($"Slides[{deck.Slides.Count}].Shapes.Count", deck.Objects(slide).Count);
        Asks($"Slides[{deck.Slides.Count}].TimeLine.MainSequence[{deck.Effects(slide).Count}].Shape.Name", text.Name);
        Keep("painted", deck);

        using var films = PresentationDocument.Open(Corpus("media"));
        var film = films.Slides.SelectMany(s => films.Objects(s.Id)).First(s => s.Kind == SlideShapeKind.Video && s.Effects.Count > 0);
        var box = films.AddShape(film.Slide, "rect", 10, 10, 50, 50);
        Does("a film's effect for a shape", films, () => films.Together(() => { box.Left = 20; film.CopyEffectsTo(box); }), d => $"{N(d.Shape(film.Slide, box.Id).Left)} {d.Shape(film.Slide, box.Id).Effects.Count}", "20 0");

        // A slide with a drawing of old shapes has a copy of it, as each slide has its own.
        using var old = PresentationDocument.Open(Corpus("legacy-vml"));
        Does("a slide with a drawing of old shapes twice", old, () => old.DuplicateSlide(old.Slides[0].Id), d => d.Slides.Count + " " + Entries(d, "ppt/drawings/").Count(e => e.EndsWith(".vml", StringComparison.Ordinal)), $"{old.Slides.Count + 1} 2");
        Asks("Slides.Count", old.Slides.Count);
        Keep("legacy", old);
    }

    static byte[] Wave(double seconds = 0.2)
    {
        var count = (int)(8000 * seconds);
        var bytes = new byte[44 + count];
        void Text(int at, string s) => System.Text.Encoding.ASCII.GetBytes(s).CopyTo(bytes, at);
        void Number(int at, int value, int size) => BitConverter.GetBytes(value).AsSpan(0, size).CopyTo(bytes.AsSpan(at));
        Text(0, "RIFF"); Number(4, 36 + count, 4); Text(8, "WAVEfmt "); Number(16, 16, 4); Number(20, 1, 2); Number(22, 1, 2); Number(24, 8000, 4); Number(28, 8000, 4); Number(32, 1, 2); Number(34, 8, 2); Text(36, "data"); Number(40, count, 4);
        for (var i = 0; i < count; i++)
            bytes[44 + i] = (byte)(128 + 40 * Math.Sin(i * 0.35));
        return bytes;
    }

    static string Moves(SlideTransition t) => $"{t.Kind}{(t.Direction is { } d ? " " + d : "")}{(t.Variant == TransitionVariant.Usual ? "" : " " + t.Variant)}{(t.Spokes == 1 ? "" : " " + N(t.Spokes))} {N(t.Seconds)} s"
        + (t.OnClick ? "" : ", no click") + (t.After is { } after ? $", after {N(after)} s" : "") + (t.Sound is { } sound ? $", {sound.Name}{(sound.Loops ? " again and again" : "")} {sound.Wave.Length}" : "") + (t.StopsSound ? ", silence" : "");

    /// <summary>The transition or the timing of each slide as the file has it, with its alternatives.</summary>
    static Dictionary<uint, string> Written(PresentationDocument deck, string what, Func<XElement, string>? told = null)
    {
        using var archive = new ZipArchive(new MemoryStream(deck.ToArray()));
        var result = new Dictionary<uint, string>();
        foreach (var slide in deck.Slides)
        {
            using var part = archive.GetEntry(slide.Part.TrimStart('/'))!.Open();
            result[slide] = string.Concat(XElement.Load(part).Elements().Where(e => e.Name.LocalName == what || e.Name.LocalName == "AlternateContent" && e.Descendants().Any(d => d.Name.LocalName == what)).Select(told ?? Bare));
        }
        return result;
    }

    static string Bare(XElement e) => e.Name.LocalName + (e.Attributes().Any(a => !a.IsNamespaceDeclaration) ? "[" + string.Join(' ', e.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName != "id").Select(a => $"{a.Name.LocalName}={a.Value}").Order()) + "]" : "")
        + (e.HasElements ? "(" + string.Join(' ', e.Elements().Select(Bare)) + ")" : e.Value);

    static int Sounds(PresentationDocument deck)
    {
        using var archive = new ZipArchive(new MemoryStream(deck.ToArray()));
        return archive.Entries.Count(e => e.FullName.EndsWith(".wav", StringComparison.Ordinal));
    }

    void Transitions()
    {
        // Every transition of PowerPoint's object model, as PowerPoint wrote it: its number is the slide's title.
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        var blank = deck.Layouts[6].Part;
        var kinds = new HashSet<SlideTransitionKind>();
        foreach (var name in new[] { "transitions-classic", "transitions-2010", "transitions-2013", "transitions-morph" })
        {
            var theirs = PresentationDocument.Open(Corpus(name));
            var (read, written, was) = ("", "", Written(theirs, "transition"));
            var ours = new List<(uint Slide, string Was, SlideTransition Transition)>();
            foreach (var slide in theirs.Slides)
            {
                if (was[slide].Length == 0)
                    continue;
                var transition = theirs.Transition(slide);
                kinds.Add(transition.Kind);
                if (transition.Kind is SlideTransitionKind.Other or SlideTransitionKind.None)
                    read += $" {was[slide]}";
                ours.Add((deck.AddSlide(deck.Slides.Count, blank), was[slide], transition));
                deck.SetTransition(ours[^1].Slide, transition);
            }
            var count = ours.Count;
            var now = Written(deck, "transition");
            foreach (var (slide, wanted, transition) in ours)
            {
                if (now[slide] != wanted)
                    written += $"\n{Moves(transition)}: {now[slide]} for {wanted}";
            }
            Is($"{name}: {N(count)} transitions have names", "", read);
            Is($"{name}: they are written as PowerPoint writes them", "", written);
        }
        Is("the kinds that are in none of these files", "None Random Other", string.Join(' ', Enum.GetValues<SlideTransitionKind>().Except(kinds)));

        deck = PresentationDocument.Open(Corpus("text-basic"));
        var slides = Enumerable.Range(0, 12).Select(_ => deck.AddSlide(deck.Slides.Count, blank)).ToList();
        Is("a slide without one", "None 1 s", Moves(deck.Transition(slides[0])));
        Does("a push", deck, () => deck.SetTransition(slides[0], new SlideTransition(SlideTransitionKind.Push, TransitionDirection.Up) { Seconds = 1.5 }), d => Moves(d.Transition(slides[0])), "Push Up 1.5 s");
        Does("another length", deck, () => deck.SetTransition(slides[0], deck.Transition(slides[0]) with { Seconds = 0.5 }), d => Moves(d.Transition(slides[0])), "Push Up 0.5 s");
        Does("by itself after a time", deck, () => deck.SetTransition(slides[1], new SlideTransition(SlideTransitionKind.Vortex) { Seconds = 4, OnClick = false, After = 2.5 }), d => Moves(d.Transition(slides[1])), "Vortex Left 4 s, no click, after 2.5 s");
        Does("only a time", deck, () => deck.SetTransition(slides[2], SlideTransition.None with { After = 3 }), d => Moves(d.Transition(slides[2])), "None 1 s, after 3 s");
        Does("a sound", deck, () => deck.SetTransition(slides[3], new SlideTransition(SlideTransitionKind.Morph) { Seconds = 2, Sound = new SlideSound(Wave(), "tone.wav") }), d => Moves(d.Transition(slides[3])), "Morph 2 s, tone.wav 1644");
        Does("the same on another slide, again and again", deck, () => deck.SetTransition(slides[4], new SlideTransition(SlideTransitionKind.Fade) { Seconds = 0.7, Sound = new SlideSound(Wave(), "tone.wav", true) }), d => Moves(d.Transition(slides[4])), "Fade 0.7 s, tone.wav again and again 1644");
        Is("one file for both", "1", N(Sounds(deck)));
        Does("silence", deck, () => deck.SetTransition(slides[5], new SlideTransition(SlideTransitionKind.Clock, TransitionDirection.Clockwise) { Spokes = 3, StopsSound = true }), d => Moves(d.Transition(slides[5])), "Clock Clockwise 3 1 s, silence");
        Does("a kind of 2013", deck, () => deck.SetTransition(slides[6], new SlideTransition(SlideTransitionKind.PageCurl, TransitionDirection.Right, TransitionVariant.Double) { Seconds = 1.25 }), d => Moves(d.Transition(slides[6])), "PageCurl Right Double 1.25 s");
        Does("another instead", deck, () => deck.SetTransition(slides[6], new SlideTransition(SlideTransitionKind.Reveal, TransitionDirection.Right, TransitionVariant.ThroughBlack)), d => Moves(d.Transition(slides[6])), "Reveal Right ThroughBlack 1 s");
        Does("a long one", deck, () => deck.SetTransition(slides[7], new SlideTransition(SlideTransitionKind.Wipe, TransitionDirection.RightDown) { Seconds = 59 }), d => Moves(d.Transition(slides[7])), "Wipe RightDown 59 s");
        Does("gone", deck, () => deck.SetTransition(slides[7], SlideTransition.None), d => Moves(d.Transition(slides[7])) + Written(d, "transition")[slides[7]], "None 1 s");
        Does("the sound of one goes", deck, () => deck.SetTransition(slides[3], deck.Transition(slides[3]) with { Sound = null }), d => Moves(d.Transition(slides[3])) + N(Sounds(d)), "Morph 2 s1");
        var versions = deck.Changes;
        deck.SetTransition(slides[4], deck.Transition(slides[4]));
        Is("the same once more is no change", 0, deck.Changes - versions);
        Refused<ArgumentException>("no such direction", () => deck.SetTransition(slides[8], new SlideTransition(SlideTransitionKind.Fade, TransitionDirection.Up)));
        Refused<ArgumentException>("no such length", () => deck.SetTransition(slides[8], new SlideTransition(SlideTransitionKind.Fade) { Seconds = 0 }));
        Refused<ArgumentException>("no sound", () => deck.SetTransition(slides[8], new SlideTransition(SlideTransitionKind.Fade) { Sound = new SlideSound([1, 2, 3], "x") }));

        // On a slide whose things move: the transition stands before the timing.
        var show = PresentationDocument.Open(Corpus("slideshow"));
        Does("before what moves", show, () => show.SetTransition(show.Slides[1], new SlideTransition(SlideTransitionKind.Cube, TransitionDirection.Up) { Seconds = 2 }),
            d => Moves(d.Transition(d.Slides[1])) + " " + string.Join(' ', d.RootOf(d.Slides[1].Part).Elements().Select(e => e.Name.LocalName)), "Cube Up 2 s cSld clrMapOvr transition timing");
        Is("its second slide as it was", "Wipe Left 1 s", Moves(show.Transition(show.Slides[2])));

        var base0 = deck.Slides.Count - slides.Count;
        string At(int i) => $"Slides[{base0 + i + 1}].SlideShowTransition";
        Asks($"{At(0)}.EntryEffect", 3855);
        Asks($"{At(0)}.Duration", 0.5);
        Asks($"{At(1)}.EntryEffect", 3863);
        Asks($"{At(1)}.Duration", 4);
        Asks($"{At(1)}.AdvanceOnTime", -1);
        Asks($"{At(1)}.AdvanceTime", 2.5);
        Asks($"{At(1)}.AdvanceOnClick", 0);
        Asks($"{At(2)}.EntryEffect", 0);
        Asks($"{At(2)}.AdvanceTime", 3);
        Asks($"{At(3)}.EntryEffect", 3954);
        Asks($"{At(3)}.Duration", 2);
        Asks($"{At(4)}.EntryEffect", 3849);
        Asks($"{At(4)}.Duration", 0.7);
        Asks($"{At(4)}.SoundEffect.Name", "tone.wav");
        Asks($"{At(4)}.LoopSoundUntilNext", -1);
        Asks($"{At(5)}.EntryEffect", 3859);
        Asks($"{At(5)}.SoundEffect.Type", 1);
        Asks($"{At(6)}.EntryEffect", 3897);
        Asks($"{At(7)}.EntryEffect", 0);
        Keep("transitions", deck);
    }

    // ---- Effects

    static string Told(SlideEffect e)
    {
        var seconds = double.IsInfinity(e.Seconds) ? "always" : Math.Round(e.Seconds, 3).ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + " s";
        var text = e.Paragraph is { } p && e.Shape is { } s ? $"/{N(e.Shape.Document.ParagraphsOf(s.Slide, s).ToList().IndexOf(p))}" : "";
        return $"{e.Shape?.Name}{text} {e.Class} {e.Kind}{(e.Direction is { } d ? " " + d : "")} {e.Start}{(e.Delay != 0 ? " +" + N(e.Delay) : "")} {seconds}" + (e.Amount is { } amount ? " by " + N(amount) : "") + (e.Color is { } color ? " " + Color(color) : "")
            + (e.Repeat != 1 ? $" x{(double.IsInfinity(e.Repeat) ? "ever" : N(e.Repeat))}" : "") + (e.AutoReverse ? " and back" : "") + (e.Rewind ? " rewound" : "") + (e.Smooth != (0, 0) ? $" smooth {N(e.Smooth.Start)} {N(e.Smooth.End)}" : "")
            + (e.BounceEnd != 0 ? $" bounces {N(e.BounceEnd)}" : "") + (e.Text != EffectText.AllAtOnce ? $" {e.Text} {Math.Round(e.TextDelay, 3).ToString(System.Globalization.CultureInfo.InvariantCulture)}" : "")
            + (e.Ending != EffectEnding.Stays ? " " + e.Ending : "") + (e.DimColor is { } dim ? " " + Color(dim) : "") + (e.Sound is { } sound ? " " + sound.Name : "") + (e.Trigger is { } by ? " on " + by.Name : "") + (e.Path is { } path ? $" along {path}" : "");
    }

    static string Effects(PresentationDocument deck, uint slide) => string.Join("\n", deck.Effects(slide).Select(Told));

    /// <summary>An effect's time node without its ids and what it moves.</summary>
    static string Nodes(SlideEffect e)
    {
        var time = FreeSlate.Pptx.SlideTiming.Find(e.Shape!.Document.RootOf(e.Shape.Document.PartOf(e.Slide)), e.Number)!;
        return System.Text.RegularExpressions.Regex.Replace(Bare(time), @"spid=\d+|grpId=\d+ |tn\[val=\d+\]|embed=\w+", "");
    }

    /// <summary>What the corpus and PowerPoint have against how we make the same effects.</summary>
    (string Lay, string Nodes, int Count, HashSet<SlideEffectKind> Kinds) Made(string path)
    {
        var (lay, nodes, count, kinds) = ("", "", 0, new HashSet<SlideEffectKind>());
        var theirs = PresentationDocument.Open(path);
        foreach (var slide in theirs.Slides)
        {
            // Every sequence laid anew is what it was.
            var was = Written(theirs, "timing")[slide];
            if (was.Length == 0)
                continue;
            var versions = theirs.Changes;
            theirs.Timed(slide, (_, timing) =>
            {
                var root = theirs.RootOf(theirs.PartOf(slide));
                foreach (var sequence in FreeSlate.Pptx.SlideTiming.Others(root).Prepend(FreeSlate.Pptx.SlideTiming.MainOf(root)).OfType<XElement>().ToList())
                    timing.Settle(sequence);
                return true;
            });
            if (theirs.Changes != versions)
            {
                lay += $"\n{slide.Id}: {First(was, Written(theirs, "timing")[slide])}";
                theirs.Undo();
            }
            using var copy = PresentationDocument.Open(path);
            foreach (var effect in theirs.Effects(slide).Where(e => e.Shape != null && e.Class != SlideEffectClass.Other))
            {
                // Those with names here; the bounce is our own, and the object model gives effects directions its menus do not have.
                if (effect.Kind is SlideEffectKind.Other or SlideEffectKind.Bounce || effect.Direction == null && effect.Directions.Count > 0)
                    continue;
                count++;
                kinds.Add(effect.Kind);
                var shape = copy.Shape(slide, effect.Shape!.Id)!;
                var ours = effect.Class switch { SlideEffectClass.Exit => shape.AddExit(effect.Kind, effect.Start), SlideEffectClass.Path => shape.AddPath(effect.Path!, effect.Start), _ => effect.Paragraph is { } p ? shape.AddEffectByParagraph(effect.Kind, effect.Start).First(e => e.Paragraph != null) : effect.WithoutText ? shape.AddEffectByParagraph(effect.Kind, effect.Start)[0] : shape.AddEffect(effect.Kind, effect.Start) };
                if (effect.Direction is { } way && ours.Direction != way) ours.Direction = way;
                if (effect.Color is { } color && ours.Color != color) ours.Color = color;
                if (effect.Amount is { } amount && ours.Amount != amount) ours.Amount = amount;
                if (effect.Class != SlideEffectClass.Media && effect.Seconds != ours.Seconds) ours.Seconds = effect.Seconds;
                if (effect.Delay != ours.Delay) ours.Delay = effect.Delay;
                if (effect.Repeat != ours.Repeat) ours.Repeat = effect.Repeat;
                if (effect.AutoReverse) ours.AutoReverse = true;
                if (effect.Rewind != ours.Rewind) ours.Rewind = effect.Rewind;
                if (effect.Smooth != ours.Smooth) ours.Smooth = effect.Smooth;
                if (effect.BounceEnd != 0) ours.BounceEnd = effect.BounceEnd;
                if (effect.Text != ours.Text) ours.Text = effect.Text;
                if (effect.Text != EffectText.AllAtOnce && effect.TextDelay != ours.TextDelay) ours.TextDelay = effect.TextDelay;
                if (effect.Ending != EffectEnding.Stays) ours.Ending = effect.Ending;
                if (effect.DimColor is { } dim) ours.DimColor = dim;
                if (effect.Sound is { } sound) ours.Sound = sound;
                // A way drawn by hand has no number, those of the gallery have.
                string Rid(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"st=\d+|end=\d+|presetClass=path presetID=\d+", "");
                var (wanted, got) = (Rid(Nodes(effect)), Rid(Nodes(ours)));
                if (wanted != got)
                    nodes += $"\n{slide.Id} {Told(effect)}: {First(wanted, got)}";
            }
        }
        return (lay, nodes, count, kinds);
    }

    /// <summary>Where two texts begin to differ.</summary>
    static string First(string wanted, string got)
    {
        var at = wanted.Zip(got).TakeWhile(p => p.First == p.Second).Count();
        string Around(string text) => text[Math.Max(0, Math.Min(at, text.Length) - 60)..Math.Min(text.Length, at + 90)];
        return $"wanted …{Around(wanted)}, got …{Around(got)}";
    }

    void EffectsTheirs()
    {
        var kinds = new HashSet<SlideEffectKind>();
        var paths = new List<string> { Corpus("animations-gallery"), Corpus("animations-text"), Corpus("slideshow") };
        paths.AddRange((Environment.GetEnvironmentVariable("SLIDE_MORE") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries));
        foreach (var path in paths)
        {
            var (lay, nodes, count, some) = Made(path);
            kinds.UnionWith(some);
            Is($"{Path.GetFileName(path)}: laid anew it is as it was", "", lay);
            Is($"{Path.GetFileName(path)}: {N(count)} effects are made as PowerPoint makes them", "", nodes);
        }
        Is("kinds in none of these files", "Bounce Play Pause Stop Other", string.Join(' ', Enum.GetValues<SlideEffectKind>().Except(kinds)));
    }

    void Animations()
    {
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        var (blank, body) = (deck.Layouts[6].Part, deck.Layouts[1].Part);
        var slide = deck.AddSlide(deck.Slides.Count, blank);
        var (one, two) = (deck.AddShape(slide, "rect", 60, 60, 200, 80, "one"), deck.AddShape(slide, "ellipse", 400, 60, 200, 80, "two words"));
        (one.Name, two.Name) = ("one", "two");
        var line = deck.AddLine(slide, 60, 300, 400, 300);
        line.Name = "line";
        Does("an entrance", deck, () => one.AddEffect(SlideEffectKind.Fade), d => Effects(d, slide), "one Entrance Fade OnClick 0.5 s");
        Does("one more, with it", deck, () => two.AddEffect(SlideEffectKind.FlyIn, EffectStart.WithPrevious), d => Effects(d, slide), "one Entrance Fade OnClick 0.5 s\ntwo Entrance FlyIn Bottom WithPrevious 0.5 s");
        var fly = two.Effects[0];
        Does("from the left", deck, () => fly.Direction = EffectDirection.Left, _ => Told(fly), "two Entrance FlyIn Left WithPrevious 0.5 s");
        Does("slower", deck, () => fly.Seconds = 1.25, _ => Told(fly), "two Entrance FlyIn Left WithPrevious 1.25 s");
        Does("later", deck, () => fly.Delay = 0.5, _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s");
        Does("after both a spin", deck, () => one.AddEffect(SlideEffectKind.Spin, EffectStart.AfterPrevious), d => Told(d.Effects(slide)[^1]), "one Emphasis Spin AfterPrevious 2 s by 360");
        // What waits for others begins when the longest of them has ended.
        string Waits(PresentationDocument d) => string.Join(' ', System.Text.RegularExpressions.Regex.Matches(Written(d, "timing")[slide], @"cTn\[fill=hold\]\(stCondLst\(cond\[delay=(\w+)\]").Select(m => m.Groups[1].Value));
        Is("the groups of the file", "indefinite 0 1750", Waits(deck));
        var spin = one.Effects[1];
        Does("the other way, by a quarter", deck, () => spin.Amount = -90, _ => Told(spin), "one Emphasis Spin AfterPrevious 2 s by -90");
        Does("the first one takes longer", deck, () => one.Effects[0].Seconds = 3, d => Waits(d), "indefinite 0 3000");
        Does("an exit", deck, () => two.AddExit(SlideEffectKind.Wipe), d => Told(d.Effects(slide)[^1]), "two Exit Wipe Bottom OnClick 0.5 s");
        Does("a line comes", deck, () => deck.Together(() => line.AddEffect(SlideEffectKind.Wipe, EffectStart.AfterPrevious).Direction = EffectDirection.Left), d => Told(d.Effects(slide)[^1]), "line Entrance Wipe Left AfterPrevious 0.5 s");
        Does("along a path", deck, () => one.AddPath("M 100 100 L 300 100 L 300 200"), d => Told(d.Effects(slide)[^1]), "one Path Path OnClick 2 s smooth 0.5 0.5 along M 0 0 L 200 0 L 200 100");
        var path = one.Effects[^1];
        Does("another path", deck, () => path.Path = "M 0 0 C 0 -100 200 -100 200 0", _ => Told(path), "one Path Path OnClick 2 s smooth 0.5 0.5 along M 0 0 C 0 -100 200 -100 200 0");
        Does("a color", deck, () => deck.Together(() => one.AddEffect(SlideEffectKind.FillColor).Color = StyleColor.FromRgb(0xC00000)), d => Told(d.Effects(slide)[^1]), "one Emphasis FillColor OnClick 2 s C00000");
        Is("the order", "one Fade, two FlyIn, one Spin, two Wipe, line Wipe, one Path, one FillColor", string.Join(", ", deck.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}")));
        Does("the color earlier", deck, () => one.Effects[^1].MoveTo(1), d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind} {e.Start}")),
            "one Fade OnClick, one FillColor OnClick, two FlyIn WithPrevious, one Spin AfterPrevious, two Wipe OnClick, line Wipe AfterPrevious, one Path OnClick");
        Is("its index", 1, one.Effects[1].Index);
        Does("with the one before", deck, () => one.Effects[1].Start = EffectStart.WithPrevious, d => Waits(d), "indefinite 0 3000 indefinite 0 500 indefinite 0");
        Does("one goes", deck, () => two.Effects[^1].Delete(), d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}")), "one Fade, one FillColor, two FlyIn, one Spin, line Wipe, one Path");
        Is("what is asked of one that is gone", "True", $"{fly.IsDeleted == false && deck.Effects(slide).All(e => !e.IsDeleted)}");
        Does("repeated", deck, () => { spin.Repeat = 3; }, _ => Told(spin), "one Emphasis Spin AfterPrevious 2 s by -90 x3");
        Does("and back, rewound and smooth", deck, () => deck.Together(() => { spin.AutoReverse = true; spin.Rewind = true; spin.Smooth = (0.3, 0.2); }), _ => Told(spin), "one Emphasis Spin AfterPrevious 2 s by -90 x3 and back rewound smooth 0.3 0.2");
        Does("with a bounce", deck, () => fly.BounceEnd = 0.4, _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s bounces 0.4");
        Is("which stands beside one without it", "AlternateContent(Choice[Requires=p14](timing Fallback(timing", string.Concat(System.Text.RegularExpressions.Regex.Matches(Written(deck, "timing")[slide], @"AlternateContent\(|Choice\[Requires=p14\]\(|timing| Fallback\(").Select(m => m.Value)));
        Does("letter by letter", deck, () => fly.Text = EffectText.ByLetter, _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s bounces 0.4 ByLetter 0.125");
        Does("faster", deck, () => fly.TextDelay = 0.05, _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s bounces 0.4 ByLetter 0.05");
        Does("no bounce", deck, () => fly.BounceEnd = 0, d => Told(fly) + Written(d, "timing")[slide][..6], "two Entrance FlyIn Left WithPrevious +0.5 1.25 s ByLetter 0.05timing");
        Does("then it dims", deck, () => fly.DimColor = StyleColor.FromRgb(0x808080), _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s ByLetter 0.05 Dims 808080");
        Does("or hides", deck, () => fly.Ending = EffectEnding.Hides, _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s ByLetter 0.05 Hides");
        Does("with a sound", deck, () => fly.Sound = new SlideSound(Wave(), "tone.wav"), _ => Told(fly), "two Entrance FlyIn Left WithPrevious +0.5 1.25 s ByLetter 0.05 Hides tone.wav");
        Is("one sound in the file", 1, Sounds(deck));
        Does("another effect instead", deck, () => fly.Become(SlideEffectKind.GrowAndTurn), _ => Told(fly), "two Entrance GrowAndTurn WithPrevious +0.5 1 s Hides tone.wav");
        Does("on a click on another", deck, () => line.Effects[0].Trigger = two, d => Told(d.Effects(slide)[^1]), "line Entrance Wipe Left OnClick 0.5 s on two");
        Does("and one after it", deck, () => deck.Together(() => one.AddEffect(SlideEffectKind.Pulse, EffectStart.AfterPrevious).Trigger = two), d => Told(d.Effects(slide)[^1]), "one Emphasis Pulse OnClick 0.5 s on two");
        Does("back among the others", deck, () => one.Effects[^1].Trigger = null, d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}{(e.Trigger == null ? "" : " on " + e.Trigger.Name)}")), "one Fade, one FillColor, two GrowAndTurn, one Spin, one Path, one Pulse, line Wipe on two");
        Does("a copy has the effects of its shape", deck, () => deck.Together(() => one.Duplicate().Name = "copy"), d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}")), "one Fade, one FillColor, two GrowAndTurn, one Spin, one Path, one Pulse, copy Fade, copy FillColor, copy Spin, copy Path, copy Pulse, line Wipe");
        Does("painted on", deck, () => line.CopyEffectsTo(one), d => string.Join(", ", one.Effects.Select(Told)), "one Entrance Wipe Left OnClick 0.5 s");
        var other = deck.AddSlide(deck.Slides.Count, blank);
        Painted();
        Does("copied to another slide", deck, () => two.CopyTo(other), d => Effects(d, other), "two Entrance GrowAndTurn WithPrevious +0.5 1 s Hides tone.wav");
        Does("the shape goes with its effects", deck, () => At(deck, deck.Slides.Count - 2, "copy").Delete(), d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}")), "two GrowAndTurn, one Wipe, line Wipe");
        Does("the object that starts others goes", deck, () => two.Delete(), d => string.Join(", ", d.Effects(slide).Select(e => $"{e.Shape!.Name} {e.Kind}")), "one Wipe");
        Does("none is left", deck, () => deck.ClearEffects(slide), d => Effects(d, slide) + Written(d, "timing")[slide], "");
        Refused<ArgumentException>("no such direction", () => two.Document.Effects(other)[0].Direction = EffectDirection.Left);
        Refused<ArgumentException>("nothing goes so", () => one.AddExit(SlideEffectKind.Spin));
        Refused<InvalidOperationException>("no film", () => one.AddEffect(SlideEffectKind.Play));
        Refused<InvalidOperationException>("no text", () => line.AddEffectByParagraph(SlideEffectKind.Fade));
        Refused<ArgumentException>("no way", () => one.AddPath("M 0 0"));

        // Sequences go with the last of their effects: PowerPoint refuses empty ones.
        foreach (var (what, goes, left) in new[] { ("what a click on another shape moved goes", "moved", "button Spin"), ("what moved by itself goes", "button", ""), ("the only one of all clicks goes", "alone", "moved Fade") })
        {
            var clicked = deck.AddSlide(deck.Slides.Count, blank);
            var (starts, moved, alone) = (deck.AddShape(clicked, "rect", 40, 40, 100, 60), deck.AddShape(clicked, "ellipse", 240, 40, 100, 60), deck.AddShape(clicked, "heart", 440, 40, 100, 60));
            (starts.Name, moved.Name, alone.Name) = ("button", "moved", "alone");
            (goes == "alone" ? alone : starts).AddEffect(SlideEffectKind.Spin);
            moved.AddEffect(SlideEffectKind.Fade).Trigger = starts;
            Does(what, deck, () => deck.Shape(clicked, goes)!.Delete(), d => string.Join(", ", d.Effects(clicked).Select(e => $"{e.Shape!.Name} {e.Kind}"))
                + (System.Text.RegularExpressions.Regex.IsMatch(Written(d, "timing").GetValueOrDefault(clicked, ""), @"childTnLst(?!\()") ? " and an empty sequence" : ""), left);
        }

        // Text by paragraphs.
        var text = deck.AddSlide(deck.Slides.Count, body);
        var place = deck.Placeholder(text, PlaceholderKind.Content)!;
        place.Text = "one\ntwo\n\nthree";
        deck.Format(place.Paragraphs[1], new ParagraphFormatting { ListLevel = 1 });
        string Steps(PresentationDocument d, uint s) => string.Join(", ", d.Effects(s).Select(e => $"{(e.WithoutText ? "the shape" : e.Paragraph is { } p ? N(d.ParagraphsOf(s, e.Shape!).ToList().IndexOf(p)) : "all")} {e.Start}"));
        Does("a text by paragraphs", deck, () => place.AddEffectByParagraph(SlideEffectKind.Fade), d => Steps(d, text), "0 OnClick, 1 WithPrevious, 3 OnClick");
        Is("its builds", "bldLst(bldP[build=p grpId=0 spid=" + N(place.Id) + "])", Built(deck, text));
        var filled = deck.AddShape(text, "rect", 600, 300, 200, 150, "a\nb");
        filled.Name = "filled";
        Does("a shape by paragraphs", deck, () => filled.AddEffectByParagraph(SlideEffectKind.FlyIn, EffectStart.AfterPrevious, 2), d => Steps(d, text), "0 OnClick, 1 WithPrevious, 3 OnClick, the shape AfterPrevious, 0 AfterPrevious, 1 AfterPrevious");
        Does("text and shape at once", deck, () => filled.AddExit(SlideEffectKind.Fade), d => Built(d, text), $"bldLst(bldP[build=p grpId=0 spid={N(place.Id)}] bldP[animBg=1 bldLvl=2 build=p grpId=0 spid={N(filled.Id)}] bldP[animBg=1 grpId=1 spid={N(filled.Id)}])");
        deck.Undo();
        Does("they go", deck, () => deck.Together(() => filled.Effects.ToList().ForEach(e => e.Delete())), d => Steps(d, text) + Built(d, text), $"0 OnClick, 1 WithPrevious, 3 OnClickbldLst(bldP[build=p grpId=0 spid={N(place.Id)}])");
        filled.AddEffectByParagraph(SlideEffectKind.Wipe);

        // Everything there is, one slide each way, for PowerPoint.
        var gallery = Enum.GetValues<SlideEffectKind>().Where(k => k < SlideEffectKind.Path).ToList();
        foreach (var leaves in new[] { false, true })
        {
            var all = deck.AddSlide(deck.Slides.Count, blank);
            foreach (var kind in gallery.Where(k => !leaves || k <= SlideEffectKind.BasicSwivel))
            {
                var shape = deck.AddShape(all, "roundRect", 20 + 115 * (deck.Objects(all).Count % 8), 20 + 75 * (deck.Objects(all).Count / 8), 105, 60, kind.ToString());
                shape.Name = kind.ToString();
                if (leaves) shape.AddExit(kind); else shape.AddEffect(kind);
            }
        }
        var base0 = deck.Slides.Count;
        foreach (var (kind, number) in Numbers)
        {
            Asks($"Slides[{base0 - 1}].TimeLine.MainSequence[{gallery.IndexOf(kind) + 1}].EffectType", number);
            if (kind <= SlideEffectKind.BasicSwivel)
            {
                Asks($"Slides[{base0}].TimeLine.MainSequence[{gallery.IndexOf(kind) + 1}].EffectType", number);
                Asks($"Slides[{base0}].TimeLine.MainSequence[{gallery.IndexOf(kind) + 1}].Exit", -1);
            }
        }

        // A slide that keeps what the steps did, asked in full.
        var kept = deck.AddSlide(deck.Slides.Count, blank);
        var shapes = Enumerable.Range(0, 8).Select(i => { var s = deck.AddShape(kept, "rect", 40 + 110 * i, 100, 100, 60, "some words"); s.Name = $"s{N(i + 1)}"; return s; }).ToList();
        shapes[0].AddEffect(SlideEffectKind.FlyIn).Direction = EffectDirection.TopRight;
        var e2 = shapes[1].AddEffect(SlideEffectKind.Wheel, EffectStart.WithPrevious);
        (e2.Amount, e2.Seconds, e2.Delay) = (3, 1.5, 0.25);
        var e3 = shapes[2].AddEffect(SlideEffectKind.Spin, EffectStart.AfterPrevious);
        (e3.Amount, e3.Repeat, e3.AutoReverse) = (180, 2, true);
        var e4 = shapes[3].AddPath("M 0 0 L 0 200");
        e4.Seconds = 3;
        var e5 = shapes[4].AddEffect(SlideEffectKind.ObjectColor);
        e5.Color = StyleColor.FromRgb(0x00B050);
        var e6 = shapes[5].AddEffect(SlideEffectKind.Zoom);
        (e6.Text, e6.Ending, e6.Sound) = (EffectText.ByWord, EffectEnding.HidesOnNextClick, new SlideSound(Wave(), "tone.wav"));
        var e7 = shapes[6].AddExit(SlideEffectKind.FloatUp);
        (e7.Rewind, e7.Smooth) = (true, (0.5, 0.5));
        var e8 = shapes[7].AddEffect(SlideEffectKind.GrowShrink);
        (e8.Amount, e8.Trigger) = (2, shapes[0]);
        string Effect(int i) => $"Slides[{deck.Slides.Count}].TimeLine.MainSequence[{i}]";
        Asks($"Slides[{deck.Slides.Count}].TimeLine.MainSequence.Count", 7);
        Asks($"{Effect(1)}.EffectParameters.Direction", 7);
        Asks($"{Effect(1)}.Shape.Name", "s1");
        Asks($"{Effect(2)}.EffectParameters.Amount", 3);
        Asks($"{Effect(2)}.Timing.Duration", 1.5);
        Asks($"{Effect(2)}.Timing.TriggerDelayTime", 0.25);
        Asks($"{Effect(2)}.Timing.TriggerType", 2);
        Asks($"{Effect(3)}.EffectParameters.Amount", 180);
        Asks($"{Effect(3)}.Timing.RepeatCount", 2);
        Asks($"{Effect(3)}.Timing.AutoReverse", -1);
        Asks($"{Effect(3)}.Timing.TriggerType", 3);
        Asks($"{Effect(4)}.Timing.Duration", 3);
        Asks($"{Effect(4)}.EffectType", 0);
        Asks($"{Effect(4)}.Behaviors[1].MotionEffect.Path", "M 0 0 L 0 0.37037 E");
        Asks($"{Effect(5)}.EffectParameters.Color2.RGB", 0x50B000);
        Asks($"{Effect(6)}.EffectInformation.TextUnitEffect", 2);
        Asks($"{Effect(6)}.EffectInformation.AfterEffect", 3);
        Asks($"{Effect(6)}.EffectInformation.SoundEffect.Name", "tone.wav");
        Asks($"{Effect(7)}.Exit", -1);
        Asks($"{Effect(7)}.Timing.RewindAtEnd", -1);
        Asks($"{Effect(7)}.Timing.SmoothStart", -1);
        Asks($"Slides[{deck.Slides.Count}].TimeLine.InteractiveSequences.Count", 1);
        Asks($"Slides[{deck.Slides.Count}].TimeLine.InteractiveSequences[1][1].Timing.TriggerShape.Name", "s1");
        Asks($"Slides[{deck.Slides.Count}].TimeLine.InteractiveSequences[1][1].Shape.Name", "s8");
        // The text that comes by paragraphs, and what was copied.
        string Of(int i) => $"Slides[{base0 - 2}].TimeLine.MainSequence[{i}]";
        Asks($"Slides[{base0 - 2}].TimeLine.MainSequence.Count", 6);
        Asks($"{Of(1)}.EffectInformation.BuildByLevelEffect", 2);
        Asks($"{Of(2)}.Paragraph", 2);
        Asks($"{Of(3)}.Paragraph", 4);
        Asks($"{Of(4)}.EffectInformation.AnimateBackground", -1);
        Asks($"{Of(5)}.Paragraph", 1);
        Asks($"Slides[{base0 - 6}].TimeLine.MainSequence.Count", 1);
        Asks($"Slides[{base0 - 6}].TimeLine.MainSequence[1].EffectType", 31);
        Asks($"Slides[{base0 - 3}].TimeLine.InteractiveSequences.Count", 1);
        // Films and sounds, and a copy for another presentation.
        var media = deck.AddSlide(deck.Slides.Count, blank);
        var (sound, button) = (deck.AddAudio(media, Wave(), 100, 100), deck.AddShape(media, "rect", 300, 100, 200, 60, "halt"));
        (sound.Name, button.Name) = ("sound", "button");
        Does("a click halts a sound", deck, () => deck.Together(() => sound.AddEffect(SlideEffectKind.Pause).Trigger = button), d => Told(d.Effects(media).Single(e => e.Trigger?.Name == "button")), "sound Media Pause OnClick 0.001 s on button");
        Does("another has it play", deck, () => sound.AddEffect(SlideEffectKind.Play), d => Told(d.Effects(media).First(e => e.Trigger == null)), "sound Media Play OnClick 0.2 s");
        Refused<InvalidOperationException>("it takes the time it takes", () => sound.Effects[0].Seconds = 3);
        Asks($"Slides[{deck.Slides.Count}].TimeLine.MainSequence[1].EffectType", 83);
        using var elsewhere = PresentationDocument.Open(Corpus("text-basic"));
        var there = elsewhere.AddSlide(elsewhere.Slides.Count, elsewhere.Layouts[6].Part);
        Does("copied to another presentation", elsewhere, () => shapes[5].CopyTo(elsewhere, there), d => Effects(d, there), "s6 Entrance Zoom In OnClick 0.5 s ByWord 0.05 HidesOnNextClick tone.wav");
        Is("its sound went with it", 1, Sounds(elsewhere));
        Keep("animations", deck);
    }

    static string Built(PresentationDocument deck, uint slide) => System.Text.RegularExpressions.Regex.Match(Written(deck, "timing")[slide], @"bldLst\(.*\)(?=\)$)").Value;

    /// <summary>The effects' numbers in PowerPoint's object model (MsoAnimEffect).</summary>
    static readonly (SlideEffectKind Kind, int Number)[] Numbers =
    [
        (SlideEffectKind.Appear, 1), (SlideEffectKind.FlyIn, 2), (SlideEffectKind.Blinds, 3), (SlideEffectKind.Box, 4), (SlideEffectKind.Checkerboard, 5), (SlideEffectKind.Circle, 6), (SlideEffectKind.Diamond, 8), (SlideEffectKind.Dissolve, 9),
        (SlideEffectKind.Fade, 10), (SlideEffectKind.PeekIn, 12), (SlideEffectKind.Plus, 13), (SlideEffectKind.RandomBars, 14), (SlideEffectKind.Split, 16), (SlideEffectKind.Stretch, 17), (SlideEffectKind.Strips, 18), (SlideEffectKind.BasicSwivel, 19),
        (SlideEffectKind.Wedge, 20), (SlideEffectKind.Wheel, 21), (SlideEffectKind.Wipe, 22), (SlideEffectKind.BasicZoom, 23), (SlideEffectKind.Bounce, 26), (SlideEffectKind.GrowAndTurn, 31), (SlideEffectKind.FloatUp, 39), (SlideEffectKind.Swivel, 41),
        (SlideEffectKind.FloatDown, 42), (SlideEffectKind.Zoom, 48), (SlideEffectKind.Expand, 50), (SlideEffectKind.FillColor, 54), (SlideEffectKind.FontColor, 56), (SlideEffectKind.FontSize, 57), (SlideEffectKind.GrowShrink, 59),
        (SlideEffectKind.LineColor, 60), (SlideEffectKind.Spin, 61), (SlideEffectKind.Transparency, 62), (SlideEffectKind.BoldFlash, 63), (SlideEffectKind.BoldReveal, 65), (SlideEffectKind.BrushColor, 66), (SlideEffectKind.Underline, 67),
        (SlideEffectKind.ObjectColor, 68), (SlideEffectKind.ColorWave, 69), (SlideEffectKind.ComplementaryColor, 70), (SlideEffectKind.ComplementaryColor2, 71), (SlideEffectKind.ContrastingColor, 72), (SlideEffectKind.Darken, 73),
        (SlideEffectKind.Desaturate, 74), (SlideEffectKind.Pulse, 75), (SlideEffectKind.ColorPulse, 76), (SlideEffectKind.GrowWithColor, 77), (SlideEffectKind.Lighten, 78), (SlideEffectKind.Teeter, 80), (SlideEffectKind.Wave, 82),
    ];
}
