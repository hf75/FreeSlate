using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

// How one slide follows another in a show (catalog: transition).
public sealed partial class PresentationDocument
{
    /// <summary>How a slide follows the one before it, and what ends it.</summary>
    public SlideTransition Transition(uint slide)
    {
        var part = PartOf(slide);
        if (MarkupCompatibility.Shown(RootOf(part)).FirstOrDefault(e => e.Name == Ns.P + "transition") is not { } said)
            return SlideTransition.None;
        var effect = said.Elements().FirstOrDefault(e => e.Name.LocalName is not ("sndAc" or "extLst"));
        var way = effect == null ? null : TransitionWays.Of(effect);
        var sound = said.Element(Ns.P + "sndAc");
        return new SlideTransition(effect == null ? SlideTransitionKind.None : way?.Kind ?? SlideTransitionKind.Other, way?.Direction, way?.Variant ?? TransitionVariant.Usual)
        {
            Spokes = way?.Spokes ?? 1,
            // Measured: what is said only as slow, medium or fast takes 1, 0.75 or 0.5 seconds.
            Seconds = long.TryParse((string?)said.Attribute(TransitionWays.P14 + "dur"), NumberStyles.None, CultureInfo.InvariantCulture, out var length) ? length / 1000.0 : said.Str("spd") switch { "slow" => 1, "med" => 0.75, _ => 0.5 },
            OnClick = said.Bool("advClick") != false,
            After = said.Long("advTm") is { } after ? after / 1000.0 : null,
            Sound = sound?.Element(Ns.P + "stSnd") is { } start && start.Element(Ns.P + "snd") is { } wave && PartNamed(part, (string?)wave.Attribute(Ns.R + "embed") ?? "") is { } bytes
                ? new SlideSound(bytes, wave.Str("name") ?? "", start.Bool("loop") == true) : null,
            StopsSound = sound?.Element(Ns.P + "endSnd") != null,
        };
    }

    /// <summary>
    /// Sets how a slide follows the one before it, and what ends it; <see cref="SlideTransition.None"/> takes all of it away. To change one thing: deck.SetTransition(slide, deck.Transition(slide) with { Seconds = 2 }).
    /// </summary>
    /// <exception cref="ArgumentException">The kind has no such direction or variant, a time is out of range, or the sound is no WAV file.</exception>
    public void SetTransition(uint slide, SlideTransition transition)
    {
        ArgumentNullException.ThrowIfNull(transition);
        var way = transition.Kind is SlideTransitionKind.None or SlideTransitionKind.Other ? null : TransitionWays.Of(transition)
            ?? throw new ArgumentException($"There is no transition {transition.Kind} with the direction {transition.Direction?.ToString() ?? "it has by itself"}, the variant {transition.Variant} and {transition.Spokes} spokes.", nameof(transition));
        // Measured: PowerPoint's object model takes lengths up to an hour, and has slides go on by themselves within a day.
        if (transition.Kind != SlideTransitionKind.None && transition.Seconds is not (>= 0.01 and <= 3600))
            throw new ArgumentException("A transition takes 0.01 to 3600 seconds.", nameof(transition));
        if (transition.After is not (null or >= 0 and <= 86399))
            throw new ArgumentException("A slide goes on by itself after 0 to 86399 seconds.", nameof(transition));
        transition.Sound?.Check();
        Edited(edit =>
        {
            var part = PartOf(slide);
            var root = edit.Root(part);
            var had = MarkupCompatibility.Shown(root).FirstOrDefault(e => e.Name == Ns.P + "transition");
            var effect = transition.Kind == SlideTransitionKind.Other ? had?.Elements().FirstOrDefault(e => e.Name.LocalName is not ("sndAc" or "extLst")) : way == null ? null : new XElement(way.Name, way.Attributes.Select(a => new XAttribute(a.Name, a.Value)));
            if (transition == Transition(slide))
                return;
            effect = effect == null ? null : new XElement(effect);
            Without(root, "transition");
            if (effect == null && transition is { OnClick: true, After: null, Sound: null, StopsSound: false })
                return;
            XElement? sound = transition.Sound is { } start
                ? new XElement(Ns.P + "stSnd", start.Loops ? new XAttribute("loop", 1) : null, new XElement(Ns.P + "snd",
                    new XAttribute(Ns.R + "embed", edit.Relate(part, "audio", edit.Medium(start.Wave, ".wav", "audio/x-wav", "audio"))), new XAttribute("name", start.Name)))
                : transition.StopsSound ? new XElement(Ns.P + "endSnd") : null;
            var length = (long)Math.Round(transition.Seconds * 1000);
            XElement Said(XElement? moves, bool exact) => new(Ns.P + "transition",
                length > 750 ? new XAttribute("spd", "slow") : length > 500 ? new XAttribute("spd", "med") : null,
                exact && length is not (1000 or 750 or 500) ? new[] { new XAttribute(XNamespace.Xmlns + "p14", TransitionWays.P14), new XAttribute(TransitionWays.P14 + "dur", length) } : null,
                transition.OnClick ? null : new XAttribute("advClick", 0),
                transition.After is { } after ? new XAttribute("advTm", (long)Math.Round(after * 1000)) : null,
                moves, sound == null ? null : new XElement(Ns.P + "sndAc", new XElement(sound)));
            // What PowerPoint 2007 does not know stands beside what it shows instead: a fade for the kinds that came later, no more than slow, medium or fast for other lengths (measured).
            var classic = effect == null || effect.Name.Namespace == Ns.P;
            var space = classic ? TransitionWays.P14 : effect!.Name.Namespace;
            var prefix = space == TransitionWays.P14 ? "p14" : space == TransitionWays.P15 ? "p15" : space == TransitionWays.P159 ? "p159" : "own";
            var made = classic && length is 1000 or 750 or 500 ? Said(effect, false)
                : new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc),
                    new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + prefix, space), new XAttribute("Requires", prefix), Said(effect, true)),
                    new XElement(Mc + "Fallback", Said(!classic ? new XElement(Ns.P + "fade") : effect == null ? null : new XElement(effect), false)));
            if (Outer(root, "timing") is { } timing)
                timing.AddBeforeSelf(made);
            else if (root.Element(Ns.P + "extLst") is { } extension)
                extension.AddBeforeSelf(made);
            else
                root.Add(made);
        });
    }

    /// <summary>What holds the transition or the timing of a slide: itself, or the alternatives it stands in.</summary>
    static XElement? Outer(XElement root, string name) => root.Elements().FirstOrDefault(e => e.Name == Ns.P + name || e.Name == Mc + "AlternateContent" && e.Elements().Elements(Ns.P + name).Any());

    /// <summary>Takes the transition or the timing of a slide away with its alternatives.</summary>
    static void Without(XElement root, string name)
    {
        while (Outer(root, name) is { } outer)
        {
            if (outer.Name != Ns.P + name && outer.Elements().Elements().Any(e => e.Name != Ns.P + name))
                outer.Elements().Elements(Ns.P + name).Remove();
            else
                outer.Remove();
        }
    }
}
