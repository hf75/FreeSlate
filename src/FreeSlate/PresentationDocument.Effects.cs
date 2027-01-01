using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;

namespace FreeSlate;

/// <summary>A sound of a transition or an effect: the bytes of a WAV file, the only kind PowerPoint takes here, and its name.</summary>
/// <param name="Loops">Whether it goes on until the next sound begins; only that of a transition can.</param>
public sealed record SlideSound(byte[] Wave, string Name, bool Loops = false)
{
    internal void Check()
    {
        if (!(Wave.Length > 12 && Wave.AsSpan().StartsWith("RIFF"u8) && Wave.AsSpan(8, 4).SequenceEqual("WAVE"u8)))
            throw new ArgumentException("The sound of a transition or an effect is a WAV file.", nameof(Wave));
    }
}

// What moves on the slides (catalog: animation).
public sealed partial class PresentationDocument
{
    /// <summary>The effects of a slide: those the clicks on the slide step through, in their order, then those a click on an object starts.</summary>
    public IReadOnlyList<SlideEffect> Effects(uint slide) => [.. SlideTiming.All(RootOf(PartOf(slide))).Select(id => new SlideEffect(this, slide, id))];

    /// <summary>Takes all effects of a slide away. Films and sounds play when they are clicked on.</summary>
    public void ClearEffects(uint slide) => Together(() =>
    {
        foreach (var effect in Effects(slide).Where(e => e.Class != SlideEffectClass.Media || e.Trigger == null).ToList())
            effect.Delete();
    });

    /// <summary>The root of a slide that is still there; null for one that is gone.</summary>
    internal XElement? TimingOf(uint slide) => (slides.FirstOrDefault(s => s.Id == slide) ?? PageAt(slide)) is { } s ? RootOf(s.Part) : null;

    /// <summary>A change of a slide's timing.</summary>
    internal T Timed<T>(uint slide, Func<Edit, SlideTiming, T> change) => Edited(edit =>
    {
        var timing = new SlideTiming(edit.Root(PartOf(slide)));
        var result = change(edit, timing);
        timing.Finish();
        return result;
    });

    /// <summary>Whether a shape has anything to see but its text: a fill or a line, of its own, its style's or its placeholder's.</summary>
    internal bool ShowsGround(uint slide, XElement shape)
    {
        if (shape.Name.LocalName != "sp")
            return true;
        static bool? Seen(XElement? holder) => holder?.Elements().FirstOrDefault(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "pattFill" or "blipFill" or "grpFill") is { } fill ? fill.Name.LocalName != "noFill" : null;
        List<XElement> chain = [shape, .. ChainOf(slide, shape)];
        bool Shows(Func<XElement, XElement?> holder, string style)
        {
            foreach (var each in chain)
            {
                if (Seen(holder(each)) is { } said)
                    return said;
                if (each.Element(Ns.P + "style")?.Element(Ns.A + style) is { } of)
                    return of.Str("idx") is not (null or "0");
            }
            return false;
        }
        return Shows(e => e.Element(Ns.P + "spPr"), "fillRef") || Shows(e => e.Element(Ns.P + "spPr")?.Element(Ns.A + "ln"), "lnRef");
    }
}

// The effects of an object.
public sealed partial class SlideShape
{
    /// <summary>The effects that move the object or its text, in the order they run in.</summary>
    public IReadOnlyList<SlideEffect> Effects => [.. deck.Effects(Slide).Where(e => e.Shape is { } shape && shape.Id == Id)];

    SlideTiming.Wanted Wanted(SlideEffectKind kind, bool leaves)
    {
        if (kind is SlideEffectKind.Play or SlideEffectKind.Pause or SlideEffectKind.Stop)
            return Media is { } media && !leaves ? new SlideTiming.Wanted(kind, SlideEffectClass.Media) { Length = (long)Math.Round((media.Length ?? 1) * 1000) } : throw new InvalidOperationException("Only a film or a sound plays.");
        return SlideTiming.Comes(kind) switch
        {
            true => new SlideTiming.Wanted(kind, leaves ? SlideEffectClass.Exit : SlideEffectClass.Entrance),
            false when !leaves => new SlideTiming.Wanted(kind, SlideEffectClass.Emphasis),
            _ => throw new ArgumentException($"{kind} has nothing {(leaves ? "go" : "come")}.", nameof(kind)),
        };
    }

    SlideEffect Added(SlideTiming.Wanted wanted, EffectStart start) => deck.Timed(Slide, (_, timing) =>
    {
        var effect = timing.Effect(wanted, SlideEffect.Node(start), Id);
        timing.Put(effect, timing.Main, null);
        timing.Listed(Element, deck.ShowsGround(Slide, Element), [effect], null);
        return new SlideEffect(deck, Slide, SlideTiming.TimeOf(effect).Long("id")!.Value);
    });

    /// <summary>
    /// Adds an effect after all others of the slide, as PowerPoint's gallery does: one that has the object come (<see cref="SlideEffectKind.Fade"/>, <see cref="SlideEffectKind.FlyIn"/> …) or stresses it
    /// (<see cref="SlideEffectKind.Spin"/>, <see cref="SlideEffectKind.Pulse"/> …), or plays a film or a sound. Its direction, time, color and the rest are set on what it gives.
    /// </summary>
    /// <exception cref="ArgumentException">It is none that can be added so: paths are added by <see cref="AddPath"/>.</exception>
    /// <exception cref="InvalidOperationException">The object is no film and no sound, and is to play.</exception>
    public SlideEffect AddEffect(SlideEffectKind kind, EffectStart start = EffectStart.OnClick) => Added(Wanted(kind, false), start);

    /// <summary>Adds an effect that has the object go: the same kinds as have one come, the other way round.</summary>
    /// <exception cref="ArgumentException">It is none that has an object go.</exception>
    public SlideEffect AddExit(SlideEffectKind kind, EffectStart start = EffectStart.OnClick) => Added(Wanted(kind, true), start);

    /// <summary>Has the object move along a path, given as SVG writes one, in points; it begins where the object is, whatever the path's first point ("M 0 0 L 200 0" moves it 200 points to the right).</summary>
    /// <exception cref="ArgumentException">The path leads nowhere.</exception>
    public SlideEffect AddPath(string path, EffectStart start = EffectStart.OnClick)
    {
        ArgumentNullException.ThrowIfNull(path);
        return Added(new SlideTiming.Wanted(SlideEffectKind.Path, SlideEffectClass.Path) { Path = MotionPath.Parts(path, deck.SlideSize) }, start);
    }

    /// <summary>
    /// Has the text of the object come, go or be stressed paragraph by paragraph: an effect for each that has text, and one for the object itself before them where it has a fill or a line. Gives them.
    /// </summary>
    /// <param name="start">How the first begins, and each paragraph that comes by itself.</param>
    /// <param name="level">Down to which level of the outline paragraphs come by themselves, 1 to 5; those below come with the one before them. 0 has all come at once, each moved by itself.</param>
    /// <param name="leaves">Whether the text goes.</param>
    /// <exception cref="InvalidOperationException">The object has no text.</exception>
    public IReadOnlyList<SlideEffect> AddEffectByParagraph(SlideEffectKind kind, EffectStart start = EffectStart.OnClick, int level = 1, bool leaves = false)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(level);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(level, 5);
        var wanted = Wanted(kind, leaves);
        var texts = Element.Name.LocalName == "sp" ? Element.Element(Ns.P + "txBody")?.Elements(Ns.A + "p").ToList() : null;
        if (wanted.Class == SlideEffectClass.Media || texts == null || texts.All(p => SlideText.Of(p).Length == 0))
            throw new InvalidOperationException("The object has no text.");
        return deck.Timed(Slide, (_, timing) =>
        {
            var (made, shows) = (new List<XElement>(), deck.ShowsGround(Slide, Element));
            if (shows)
                made.Add(timing.Effect(wanted, SlideEffect.Node(start), Id, null, true));
            for (var i = 0; i < texts.Count; i++)
            {
                // Measured: paragraphs without text have no effect.
                if (SlideText.Of(texts[i]).Length == 0)
                    continue;
                var alone = made.Count == 0 || (texts[i].Element(Ns.A + "pPr").Long("lvl") ?? 0) < level;
                made.Add(timing.Effect(wanted, SlideEffect.Node(alone ? start : EffectStart.WithPrevious), Id, i));
            }
            var main = timing.Main;
            timing.Lay(main, [.. SlideTiming.Effects(main), .. made]);
            timing.Listed(Element, shows, made, level);
            return made.Select(e => new SlideEffect(deck, Slide, SlideTiming.TimeOf(e).Long("id")!.Value)).ToList();
        });
    }

    /// <summary>
    /// Gives another object the effects of this one, as the Animation Painter does: they come after all others of its slide, in place of those the other had, and move it as a whole, also where they move this one in parts
    /// or by paragraphs. What plays a film or a sound is left out.
    /// </summary>
    /// <exception cref="ArgumentException">It is an object of another presentation.</exception>
    public void CopyEffectsTo(SlideShape other)
    {
        ArgumentNullException.ThrowIfNull(other);
        if (other.deck != deck)
            throw new ArgumentException("The object is of another presentation.", nameof(other));
        if (other.Equals(this))
            return;
        deck.Edited(edit =>
        {
            foreach (var effect in other.Effects)
                effect.Delete();
            if (Effects.Count > 0)
            {
                deck.Timed(other.Slide, (_, timing) =>
                {
                    timing.Paint(deck.RootOf(deck.PartOf(Slide)), Id, other.Element, deck.ShowsGround(other.Slide, other.Element), copy => PresentationDocument.Linked(edit, deck, deck.PartOf(Slide), deck.PartOf(other.Slide), copy));
                    return true;
                });
            }
        });
    }
}
