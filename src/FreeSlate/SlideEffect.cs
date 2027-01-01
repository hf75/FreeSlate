using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate;

/// <summary>
/// The effects that move what is on a slide, by the names of PowerPoint's gallery. The first ones have something come, or go: PowerPoint's Fly In and Fly Out are both <see cref="FlyIn"/>, Stretch and Collapse
/// both <see cref="Stretch"/>, Appear and Disappear both <see cref="Appear"/>. The others stress what is there.
/// </summary>
public enum SlideEffectKind
{
    Appear, Fade, FlyIn, FloatUp, FloatDown, Split, Wipe, Circle, Box, Diamond, Plus, Wheel, RandomBars, GrowAndTurn, Zoom, Swivel, Bounce, Blinds, Checkerboard, Dissolve, PeekIn, Strips, Wedge, Expand, BasicZoom, Stretch,
    BasicSwivel,
    Pulse, ColorPulse, Teeter, Spin, GrowShrink, Desaturate, Darken, Lighten, Transparency, ObjectColor, ComplementaryColor, ComplementaryColor2, ContrastingColor, LineColor, FillColor, BrushColor, FontColor, FontSize,
    Underline, BoldFlash, BoldReveal, Wave, ColorWave, GrowWithColor,
    /// <summary>The object moves along a path (<see cref="SlideEffect.Path"/>).</summary>
    Path,
    /// <summary>Plays a film or a sound from its beginning.</summary>
    Play,
    /// <summary>Halts a film or a sound, or has it go on.</summary>
    Pause,
    Stop,
    /// <summary>One FreeSlate has no name for.</summary>
    Other,
}

/// <summary>What an effect does with its object, as PowerPoint's animation pane tells them apart by their colors.</summary>
public enum SlideEffectClass
{
    Entrance, Emphasis, Exit, Path,
    /// <summary>It plays or halts a film or a sound.</summary>
    Media,
    Other,
}

/// <summary>When an effect begins.</summary>
public enum EffectStart
{
    /// <summary>With the next click; the click on its <see cref="SlideEffect.Trigger"/> where it has one.</summary>
    OnClick,
    WithPrevious,
    AfterPrevious,
}

/// <summary>The side an effect comes from, or goes to where the object leaves, and the other ways effects run.</summary>
public enum EffectDirection
{
    Bottom, Left, Right, Top, BottomLeft, TopLeft, TopRight, BottomRight, Horizontal, Vertical, In, Out, InSlightly, OutSlightly,
    /// <summary>A zoom out of the slide's middle, or into it.</summary>
    Center,
    VerticalIn, VerticalOut, HorizontalIn, HorizontalOut,
}

/// <summary>How an effect takes the text of a shape.</summary>
public enum EffectText
{
    AllAtOnce, ByWord, ByLetter,
}

/// <summary>What becomes of an object once its effect is over.</summary>
public enum EffectEnding
{
    Stays,
    /// <summary>It takes a color at the next click (<see cref="SlideEffect.DimColor"/>).</summary>
    Dims,
    Hides, HidesOnNextClick,
}

/// <summary>
/// An effect of a slide's animation (catalog: animation): what it moves, how, when it begins and how long it takes. It stays the same effect when others come and go; once it is taken away, what is asked of it
/// throws <see cref="InvalidOperationException"/>. Every change is a version of the presentation, to be undone and done again. What PowerPoint writes for each was measured with its object model (PowerPoint 365).
/// </summary>
public sealed class SlideEffect : IEquatable<SlideEffect>
{
    readonly PresentationDocument deck;
    readonly long id;

    internal SlideEffect(PresentationDocument deck, uint slide, long id) => (this.deck, Slide, this.id) = (deck, slide, id);

    /// <summary>The slide's id in the presentation (<see cref="DeckSlide.Id"/>).</summary>
    public uint Slide { get; }

    public bool Equals(SlideEffect? other) => other is not null && other.deck == deck && other.Slide == Slide && other.id == id;

    public override bool Equals(object? other) => Equals(other as SlideEffect);

    public override int GetHashCode() => HashCode.Combine(Slide, id);

    public override string ToString() => IsDeleted ? "deleted" : $"{Class} {Kind}";

    /// <summary>The number of its time node in the file.</summary>
    internal long Number => id;

    XElement? Known => deck.TimingOf(Slide) is { } root ? SlideTiming.Find(root, id) : null;

    /// <summary>Whether the effect was taken away, with its object perhaps.</summary>
    public bool IsDeleted => Known == null;

    XElement Time => Known ?? throw new InvalidOperationException("The effect was taken away.");

    /// <summary>Changes the effect and lays its sequence anew, for those after it may begin when it ends.</summary>
    void Change(Action<SlideTiming, XElement> change) => deck.Timed(Slide, (_, timing) =>
    {
        change(timing, Time);
        if (Known?.Parent is { } node && SlideTiming.SequenceOf(node) is { } sequence)
            timing.Settle(sequence);
        return true;
    });

    // ---- What it is

    /// <summary>The effect by its name in the gallery.</summary>
    public SlideEffectKind Kind => SlideTiming.KindOf(Time);

    public SlideEffectClass Class => SlideTiming.ClassOf(Time);

    /// <summary>The object it moves; null for one that is gone, or where it moves none.</summary>
    public SlideShape? Shape => SlideTiming.TargetOf(Time.Parent!) is { } shape && deck.Find(Slide, shape) != null ? new SlideShape(deck, Slide, shape) : null;

    /// <summary>The paragraph of the object's text it moves, by its id; null where it moves the whole object.</summary>
    public int? Paragraph => At is { } at && Shape is { } shape && deck.ParagraphsOf(Slide, shape) is var all && at < all.Count ? all[(int)at] : null;

    /// <summary>Whether it moves the object without its text, whose paragraphs have effects of their own.</summary>
    public bool WithoutText => SlideTiming.Target(Time.Parent!)?.Element(Ns.P + "bg") != null;

    long? At => SlideTiming.Target(Time.Parent!)?.Element(Ns.P + "txEl")?.Element(Ns.P + "pRg").Long("st");

    /// <summary>Puts another effect in the place of this one, as choosing another in PowerPoint's gallery does: it begins as this one does and takes the time usual for it.</summary>
    /// <param name="kind">An effect that has the object come or go is an entrance, as long as this one is no exit.</param>
    /// <exception cref="ArgumentException">It is none the object can have.</exception>
    public void Become(SlideEffectKind kind)
    {
        var @class = SlideTiming.Comes(kind) switch { true => Class == SlideEffectClass.Exit ? SlideEffectClass.Exit : SlideEffectClass.Entrance, false => SlideEffectClass.Emphasis, _ => throw new ArgumentException($"An effect becomes no {kind}; add one.", nameof(kind)) };
        if (Class is SlideEffectClass.Media or SlideEffectClass.Other)
            throw new InvalidOperationException("What plays a film or a sound becomes no other effect.");
        Change((timing, time) =>
        {
            foreach (var name in new[] { "accel", "decel", "autoRev", "repeatCount", "repeatDur" })
                time.SetAttributeValue(name, null);
            time.SetAttributeValue(TransitionWays.P14 + "presetBounceEnd", null);
            Remake(timing, time, new SlideTiming.Wanted(kind, @class));
            timing.Spell(time, kind);
            if (At == null && Shape is { } shape)
                timing.Listed(shape.Element, deck.ShowsGround(Slide, shape.Element), [time.Parent!], null);
        });
    }

    static void Remake(SlideTiming timing, XElement time, SlideTiming.Wanted wanted)
    {
        var target = new XElement(SlideTiming.Target(time.Parent!)?.Parent ?? throw new InvalidOperationException("The effect moves no object."));
        var (fill, bounce) = ((string?)time.Attribute("fill"), (string?)time.Attribute(TransitionWays.P14 + "presetBounceEnd"));
        timing.Make(time, wanted, () => new XElement(target));
        if (fill == "remove")
            time.SetAttributeValue("fill", fill);
        if (bounce != null)
            SlideTiming.Bounces(time, bounce);
    }

    /// <summary>The effect with something else of it, its length, color and direction as they are where nothing else is said.</summary>
    void Remade(Func<SlideTiming.Wanted, SlideTiming.Wanted> with) => Change((timing, time) =>
    {
        var seconds = Seconds;
        Remake(timing, time, with(new SlideTiming.Wanted(Kind, Class) { Way = Direction, Color = Color, Amount = Amount, Length = double.IsInfinity(seconds) ? -1 : (long)Math.Round(seconds * 1000) }));
    });

    /// <summary>The directions the effect has, the usual one first; none for one that runs one way only.</summary>
    public IReadOnlyList<EffectDirection> Directions => SlideTiming.Ways(Kind, Class);

    /// <summary>The side it comes from or goes to; null where it has no directions.</summary>
    /// <exception cref="ArgumentException">The effect has no such direction (see <see cref="Directions"/>).</exception>
    public EffectDirection? Direction
    {
        get => SlideTiming.WayOf(Time);
        set
        {
            if (value is not { } way || !Directions.Contains(way))
                throw new ArgumentException($"{Kind} has no direction {value}.", nameof(value));
            Remade(w => w with { Way = way });
        }
    }

    /// <summary>
    /// How much the effect does: by how many degrees it spins the object (<see cref="SlideEffectKind.Spin"/>, 360; less than 0 counterclockwise), to what part of its size the object or its letters grow
    /// (<see cref="SlideEffectKind.GrowShrink"/>, <see cref="SlideEffectKind.FontSize"/>, 1.5), how transparent it gets (<see cref="SlideEffectKind.Transparency"/>, 0.5), with how many spokes a wheel opens
    /// (<see cref="SlideEffectKind.Wheel"/>, 1). Null for the others.
    /// </summary>
    /// <exception cref="InvalidOperationException">The effect has no amount.</exception>
    public double? Amount
    {
        get
        {
            var time = Time;
            var kind = SlideTiming.KindOf(time);
            if (SlideTiming.UsualAmount(kind) is not { } usual)
                return null;
            return kind switch
            {
                SlideEffectKind.Spin => time.Descendants(Ns.P + "animRot").FirstOrDefault().Long("by") / 60000.0,
                SlideEffectKind.GrowShrink => time.Descendants(Ns.P + "animScale").FirstOrDefault() is { } scale ? Dml.Number(scale.Element(Ns.P + "to") ?? scale.Element(Ns.P + "by"), "x", 150000) / 100000 : usual,
                SlideEffectKind.FontSize => Dml.Number(time.Descendants(Ns.P + "anim").FirstOrDefault(), "to", usual),
                SlideEffectKind.Transparency => Math.Round(1 - Dml.Number(time.Descendants(Ns.P + "set").FirstOrDefault()?.Element(Ns.P + "to")?.Element(Ns.P + "strVal"), "val", 1 - usual), 4),
                _ => time.Long("presetSubtype"),
            };
        }
        set
        {
            if (Amount == null || value is not { } amount)
                throw new InvalidOperationException($"{Kind} has no amount.");
            var fits = Kind switch { SlideEffectKind.Spin => Math.Abs(amount) <= 360000, SlideEffectKind.Transparency => amount is >= 0 and <= 1, SlideEffectKind.Wheel => amount is 1 or 2 or 3 or 4 or 8, _ => amount is > 0 and <= 100 };
            if (!fits)
                throw new ArgumentOutOfRangeException(nameof(value), amount, "Degrees up to a thousand turns, a transparency between 0 and 1, 1, 2, 3, 4 or 8 spokes, or a part of the size up to 100 times.");
            Remade(w => w with { Amount = amount });
        }
    }

    /// <summary>The color the effect gives, or passes through; null for one that gives none.</summary>
    /// <exception cref="InvalidOperationException">The effect gives no color.</exception>
    public StyleColor? Color
    {
        get
        {
            var time = Time;
            if (SlideTiming.UsualColor(SlideTiming.KindOf(time)) is not { } usual)
                return null;
            var to = time.Descendants(Ns.P + "to").FirstOrDefault(t => t.Element(Ns.P + "strVal") == null);
            return (to?.Element(Ns.P + "clrVal") ?? to) is { } color ? ShapeColors.Read(color) ?? usual : usual;
        }
        set
        {
            if (Color == null || value is not { } color)
                throw new InvalidOperationException($"{Kind} gives no color.");
            Remade(w => w with { Color = color });
        }
    }

    /// <summary>
    /// The way an object moves along, as a path as SVG writes one, in points: it begins where the object's middle is, whatever its first point ("M 0 0 L 200 0 C 250 0 250 100 200 100 Z"). Null for other effects.
    /// </summary>
    /// <exception cref="InvalidOperationException">The effect moves nothing along a path.</exception>
    public string? Path
    {
        get => Class == SlideEffectClass.Path && Time.Descendants(Ns.P + "animMotion").FirstOrDefault().Str("path") is { } path ? MotionPath.Points(path, deck.SlideSize) : null;
        set
        {
            if (Class != SlideEffectClass.Path || Time.Descendants(Ns.P + "animMotion").FirstOrDefault() is null)
                throw new InvalidOperationException("The effect moves nothing along a path.");
            ArgumentNullException.ThrowIfNull(value);
            var path = MotionPath.Parts(value, deck.SlideSize);
            Change((_, time) =>
            {
                var moves = time.Descendants(Ns.P + "animMotion").First();
                moves.SetAttributeValue("path", path);
                moves.SetAttributeValue("ptsTypes", moves.Attribute("ptsTypes") == null ? null : "");
                time.SetAttributeValue("presetID", 0);
            });
        }
    }

    // ---- When it runs

    /// <summary>When the effect begins.</summary>
    public EffectStart Start
    {
        get => SlideTiming.Start(Time.Parent!) switch { "withEffect" => EffectStart.WithPrevious, "afterEffect" => EffectStart.AfterPrevious, _ => EffectStart.OnClick };
        set => Change((_, time) => time.SetAttributeValue("nodeType", Node(value)));
    }

    internal static string Node(EffectStart start) => start switch { EffectStart.WithPrevious => "withEffect", EffectStart.AfterPrevious => "afterEffect", _ => "clickEffect" };

    /// <summary>How many seconds it waits after that.</summary>
    public double Delay
    {
        get => Dml.Number(Time.Element(Ns.P + "stCondLst")?.Elements(Ns.P + "cond").FirstOrDefault(), "delay", 0) / 1000;
        set
        {
            Check(value, 0, 3600);
            Change((_, time) =>
            {
                var conditions = time.Element(Ns.P + "stCondLst");
                if (conditions == null)
                    time.AddFirst(conditions = new XElement(Ns.P + "stCondLst"));
                if (conditions.Element(Ns.P + "cond") is not { } first)
                    conditions.Add(first = new XElement(Ns.P + "cond"));
                first.SetAttributeValue("delay", Dml.Text(Math.Round(value * 1000)));
            });
        }
    }

    static void Check(double value, double from, double to)
    {
        if (!(value >= from && value <= to))
            throw new ArgumentOutOfRangeException(nameof(value), value, $"A time of {Dml.Text(from)} to {Dml.Text(to)} seconds.");
    }

    /// <summary>How many seconds it takes, once; infinite for one that lasts as long as the slide shows. Given another time, all its movements take their part of it.</summary>
    /// <exception cref="InvalidOperationException">It plays a film or a sound, which takes the time it takes.</exception>
    public double Seconds
    {
        get => SlideTiming.Once(Time) / 1000;
        set
        {
            if (Class == SlideEffectClass.Media)
                throw new InvalidOperationException("A film or a sound takes the time it takes.");
            Check(value, 0.001, 3600);
            Change((_, time) => SlideTiming.Stretch(time, value * 1000));
        }
    }

    /// <summary>How often it runs: 1 as a rule, infinite until the slide ends.</summary>
    public double Repeat
    {
        get => Time.Str("repeatCount") is { } count ? count == "indefinite" ? double.PositiveInfinity : Dml.Number(Time, "repeatCount", 1000) / 1000 : 1;
        set
        {
            if (!(value > 0) || value > 9999 && !double.IsInfinity(value))
                throw new ArgumentOutOfRangeException(nameof(value), value, "An effect runs up to 9999 times, or without end.");
            Change((_, time) => time.SetAttributeValue("repeatCount", value == 1 ? null : double.IsInfinity(value) ? "indefinite" : Dml.Text(Math.Round(value * 1000))));
        }
    }

    /// <summary>Whether it runs backwards once it has run.</summary>
    public bool AutoReverse { get => Time.Bool("autoRev") == true; set => Change((_, time) => time.SetAttributeValue("autoRev", value ? 1 : null)); }

    /// <summary>Whether the object is as it was before once the effect is over, as a film is rewound.</summary>
    public bool Rewind { get => Time.Str("fill") == "remove"; set => Change((_, time) => time.SetAttributeValue("fill", value ? "remove" : "hold")); }

    /// <summary>During what part of its time it gets faster, and during what part slower at the end; 0.5 and 0.5 is PowerPoint's Smooth Start and Smooth End to the full. Paths have both from the beginning.</summary>
    public (double Start, double End) Smooth
    {
        get => (Dml.Number(Time, "accel", 0) / 100000, Dml.Number(Time, "decel", 0) / 100000);
        set
        {
            if (!(value.Start >= 0 && value.End >= 0 && value.Start + value.End <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), "Both are parts of the whole time, together not more than it.");
            Change((_, time) =>
            {
                time.SetAttributeValue("accel", value.Start == 0 ? null : Dml.Text(Math.Round(value.Start * 100000)));
                time.SetAttributeValue("decel", value.End == 0 ? null : Dml.Text(Math.Round(value.End * 100000)));
            });
        }
    }

    /// <summary>During what part of its time the object bounces at the end; 0 for not at all. PowerPoint does so since 2010, for what moves.</summary>
    public double BounceEnd
    {
        get => long.TryParse((string?)Time.Attribute(TransitionWays.P14 + "presetBounceEnd"), out var part) ? part / 100000.0 : 0;
        set
        {
            if (!(value is >= 0 and <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A part of the whole time.");
            Change((_, time) => SlideTiming.Bounces(time, value == 0 ? null : Dml.Text(Math.Round(value * 100000))));
        }
    }

    // ---- Texts, and what comes after

    /// <summary>How it takes the text of a shape: all at once, word by word or letter by letter.</summary>
    public EffectText Text
    {
        get => Time.Element(Ns.P + "iterate").Str("type") switch { "lt" => EffectText.ByLetter, "wd" => EffectText.ByWord, _ => EffectText.AllAtOnce };
        set => Change((_, time) => SlideTiming.Spelled(time, value switch { EffectText.ByLetter => "lt", EffectText.ByWord => "wd", _ => null }, null));
    }

    /// <summary>How many seconds after the one before each word or letter begins; a tenth of <see cref="Seconds"/> from the beginning. 0 where the text comes all at once.</summary>
    /// <exception cref="InvalidOperationException">The text comes all at once.</exception>
    public double TextDelay
    {
        get => SlideTiming.Spelling(Time) / 1000;
        set
        {
            Check(value, 0, 3600);
            if (Text == EffectText.AllAtOnce)
                throw new InvalidOperationException("The text comes all at once.");
            Change((_, time) => SlideTiming.Spelled(time, Time.Element(Ns.P + "iterate").Str("type"), value * 1000));
        }
    }

    /// <summary>What becomes of the object once the effect is over.</summary>
    public EffectEnding Ending
    {
        get => SlideTiming.Ending(Time) is not { } after ? EffectEnding.Stays : after.Name.LocalName == "animClr" ? EffectEnding.Dims : after.Descendants(Ns.P + "cTn").FirstOrDefault().Str("masterRel") == "nextClick" ? EffectEnding.HidesOnNextClick : EffectEnding.Hides;
        set => Change((timing, time) => timing.End(time, value, DimColor ?? StyleColor.FromTheme(2)));
    }

    /// <summary>The color the object takes at the next click once the effect is over; null for none. Given one, it dims so.</summary>
    public StyleColor? DimColor
    {
        get => SlideTiming.Ending(Time) is { } after && after.Name.LocalName == "animClr" && after.Element(Ns.P + "to") is { } color ? ShapeColors.Read(color) : null;
        set => Change((timing, time) => timing.End(time, value == null ? EffectEnding.Stays : EffectEnding.Dims, value ?? default));
    }

    /// <summary>The sound that plays when the effect begins, a WAV file; null for none.</summary>
    /// <exception cref="ArgumentException">The bytes are no WAV file.</exception>
    public SlideSound? Sound
    {
        get => SlideTiming.SoundOf(Time) is { } sound && deck.PartNamed(deck.PartOf(Slide), (string?)sound.Attribute(Ns.R + "embed") ?? "") is { } bytes ? new SlideSound(bytes, sound.Str("name") ?? "") : null;
        set
        {
            value?.Check();
            deck.Timed(Slide, (edit, timing) =>
            {
                var part = deck.PartOf(Slide);
                timing.Sounds(Time, value == null ? null : (edit.Relate(part, "audio", edit.Medium(value.Wave, ".wav", "audio/x-wav", "audio")), value.Name));
                return true;
            });
        }
    }

    // ---- Its place among the others

    /// <summary>The object a click on which starts the effect; null for one the clicks on the slide come to. Given one, the effect is the last of those the click starts.</summary>
    public SlideShape? Trigger
    {
        get => SlideTiming.TriggerOf(SlideTiming.SequenceOf(Time.Parent!)) is { } shape && deck.Find(Slide, shape) != null ? new SlideShape(deck, Slide, shape) : null;
        set
        {
            if (value != null && (value.Document != deck || value.Slide != Slide))
                throw new ArgumentException("The object is on another slide.", nameof(value));
            if (Equals(value, Trigger))
                return;
            deck.Timed(Slide, (_, timing) =>
            {
                var effect = Time.Parent!;
                if (value != null)
                    SlideTiming.TimeOf(effect).SetAttributeValue("nodeType", "clickEffect");
                timing.Put(effect, value == null ? timing.Main : timing.Triggered(value.Id), null);
                return true;
            });
        }
    }

    /// <summary>Its place among the effects that run with it: all those of the slide, or those a click on its <see cref="Trigger"/> starts; from 0.</summary>
    public int Index => Time.Parent is { } node ? SlideTiming.Effects(SlideTiming.SequenceOf(node)).IndexOf(node) : 0;

    /// <summary>Has the effect run at another place among them.</summary>
    /// <param name="index">From 0.</param>
    public void MoveTo(int index)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        deck.Timed(Slide, (_, timing) =>
        {
            timing.Put(Time.Parent!, SlideTiming.SequenceOf(Time.Parent!), index);
            return true;
        });
    }

    /// <summary>Takes the effect away; its object stays.</summary>
    public void Delete() => deck.Timed(Slide, (_, timing) =>
    {
        timing.Put(Time.Parent!, null, null);
        return true;
    });
}
