using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Pptx;

/// <summary>
/// Effects added, changed and taken away: what each moves, how long it takes, the list that says which of them belong to one text (p:bldLst), and the alternatives a timing stands in that PowerPoint 2007 does
/// not know whole. Measured: what PowerPoint 365 saves after its object model made the same changes.
/// </summary>
sealed partial class SlideTiming
{
    static readonly XNamespace Mc = MarkupCompatibility.Mc;
    static readonly XNamespace P14 = TransitionWays.P14;

    /// <summary>The timing of a slide, in the alternative that counts where it stands in some.</summary>
    static XElement? Element(XElement slide) => slide.Element(P + "timing") ?? (Alternatives(slide) is { } all ? MarkupCompatibility.Chosen(all, false)?.Element(P + "timing") : null);

    static XElement? Alternatives(XElement slide) => slide.Elements(Mc + "AlternateContent").FirstOrDefault(a => a.Elements().Elements(P + "timing").Any());

    /// <summary>Takes the timing that counts out of its alternatives for the time of a change.</summary>
    void Alone()
    {
        if (Alternatives(slide) is not { } all || Element(slide) is not { } timing)
            return;
        timing.Remove();
        all.ReplaceWith(timing);
    }

    /// <summary>
    /// Ends a change: what is said of builds that no effect has any more goes, and a timing with what came with PowerPoint 2010 (a bounce at the end, a bookmark of a film) stands beside one without it, as
    /// PowerPoint writes both.
    /// </summary>
    public void Finish()
    {
        if (Element(slide) is not { } timing || timing.Parent != slide)
            return;
        if (timing.Element(P + "bldLst") is { } builds)
        {
            var used = timing.Descendants(P + "par").Where(IsEffect).Select(e => (TargetOf(e), (string?)Time(e)!.Attribute("grpId") ?? "0")).ToHashSet();
            builds.Elements().Where(b => b.Long("spid") is { } id && !used.Contains(((uint)id, (string?)b.Attribute("grpId") ?? "0"))).Remove();
            if (!builds.HasElements)
                builds.Remove();
        }
        if (!timing.Descendants().Any(e => e.Name.Namespace == P14 || e.Attributes().Any(a => a.Name.Namespace == P14)))
            return;
        var plain = new XElement(timing);
        plain.Descendants(P + "seq").Where(s => s.Descendants().Any(e => e.Name.Namespace == P14)).Remove();
        plain.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == P14).Remove();
        var place = new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc));
        timing.AddBeforeSelf(place);
        timing.Remove();
        place.Add(new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + "p14", P14), new XAttribute("Requires", "p14"), timing), new XElement(Mc + "Fallback", plain));
    }

    // ---- Effects found

    static long? IdOf(XElement? time) => time.Long("id");

    /// <summary>The time node of an effect by its number; null where it is gone.</summary>
    public static XElement? Find(XElement slide, long id) => Element(slide)?.Descendants(P + "cTn").FirstOrDefault(t => IdOf(t) == id && t.Parent is { } node && IsEffect(node));

    /// <summary>The numbers of all effects of a slide: those of the main sequence in their order, then those a click on an object starts.</summary>
    public static IEnumerable<long> All(XElement slide) => Effects(MainOf(slide)).Concat(Others(slide).SelectMany(Effects)).Select(e => IdOf(Time(e))).OfType<long>();

    /// <summary>The sequence an effect is in.</summary>
    public static XElement? SequenceOf(XElement effect) => effect.Ancestors(P + "cTn").FirstOrDefault(t => (string?)t.Attribute("nodeType") is "mainSeq" or "interactiveSeq");

    /// <summary>What an effect moves, as its nodes say.</summary>
    public static XElement? Target(XElement effect) => effect.Descendants(P + "spTgt").FirstOrDefault();

    public static uint? TargetOf(XElement effect) => Target(effect).Long("spid") is >= 0 and <= uint.MaxValue and var id ? (uint)id : null;

    /// <summary>The object a click on which starts the effects of a sequence; null for the main one.</summary>
    public static uint? TriggerOf(XElement? sequence) => (string?)sequence?.Attribute("nodeType") == "interactiveSeq"
        && sequence!.Element(P + "stCondLst")?.Descendants(P + "spTgt").FirstOrDefault().Long("spid") is >= 0 and <= uint.MaxValue and var id ? (uint)id : null;

    // ---- Lengths

    /// <summary>How long an effect takes once, as PowerPoint's Duration says it: until the last of its movements ends, in thousandths of a second.</summary>
    public static double Once(XElement time)
    {
        var length = 0.0;
        foreach (var inner in Movements(time))
            length = Math.Max(length, Delay(inner) + Length(inner));
        return length;
    }

    /// <summary>The time nodes of an effect's movements.</summary>
    static IEnumerable<XElement> Movements(XElement time) => (time.Element(P + "childTnLst")?.Elements() ?? []).Select(c => Time(c) ?? Time(c.Element(P + "cBhvr"))).OfType<XElement>();

    /// <summary>
    /// Has an effect take another time: each movement takes its part of it and begins at its part (measured of effects with several movements). What is seen from the beginning stays so; what is seen, or gone,
    /// only at the end is that in the last thousandth of a second.
    /// </summary>
    public static void Stretch(XElement time, double to)
    {
        var from = Once(time);
        to = Math.Max(1, Math.Round(to));
        foreach (var inner in Movements(time))
        {
            var (delay, dur) = (Delay(inner), (string?)inner.Attribute("dur"));
            void Delayed(double at)
            {
                var conditions = inner.Element(P + "stCondLst");
                if (conditions == null)
                    inner.AddFirst(conditions = Begins());
                if (conditions.Elements(P + "cond").FirstOrDefault() is { } first)
                    first.SetAttributeValue("delay", Dml.Text(at));
                else
                    conditions.Add(After(Dml.Text(at)));
            }
            if (dur == "1" && inner.Parent?.Parent?.Name == P + "set")
            {
                if (delay + 1 >= from)
                    Delayed(to - 1);
            }
            else if (dur == "indefinite")
                inner.SetAttributeValue("dur", Dml.Text(to));
            else if (dur != null && from is > 0 and < double.PositiveInfinity)
            {
                inner.SetAttributeValue("dur", Dml.Text(Math.Max(1, Math.Round(Milliseconds(dur) * to / from))));
                if (delay > 0)
                    Delayed(Math.Round(delay * to / from));
            }
        }
    }

    // ---- Effects added

    static XElement Aim(uint shape, int? paragraph = null, bool ground = false) => new(P + "tgtEl", new XElement(P + "spTgt", new XAttribute("spid", shape),
        ground ? new XElement(P + "bg") : null, paragraph is { } at ? new XElement(P + "txEl", new XElement(P + "pRg", new XAttribute("st", at), new XAttribute("end", at))) : null));

    /// <summary>A new effect, not yet in a sequence.</summary>
    /// <param name="paragraph">The paragraph it moves, from 0; null for the whole object.</param>
    /// <param name="ground">Whether it moves the object without its text.</param>
    public XElement Effect(Wanted wanted, string start, uint shape, int? paragraph = null, bool ground = false)
    {
        if (wanted.Class == SlideEffectClass.Media)
        {
            var call = Call(shape, wanted.Kind == SlideEffectKind.Pause, (wanted.Length ?? 1000) / 1000.0, start);
            if (wanted.Kind == SlideEffectKind.Stop)
            {
                Time(call)!.SetAttributeValue("presetID", 3);
                var command = call.Descendants(P + "cmd").First();
                command.SetAttributeValue("cmd", "stop");
                Time(command.Element(P + "cBhvr"))!.SetAttributeValue("dur", 1);
            }
            return call;
        }
        var time = new XElement(P + "cTn", Id(), wanted.Class == SlideEffectClass.Path ? new[] { new XAttribute("accel", 50000), new XAttribute("decel", 50000) } : null, new XAttribute("nodeType", start), Begins(After("0")), ByLetters(wanted.Kind));
        Make(time, wanted, () => Aim(shape, paragraph, ground));
        return new XElement(P + "par", time);
    }

    /// <summary>Whether an effect moves only the letters of a shape.</summary>
    static bool OnLetters(SlideEffectKind kind) => kind is SlideEffectKind.FontColor or SlideEffectKind.FontSize or SlideEffectKind.BoldFlash or SlideEffectKind.BoldReveal or SlideEffectKind.Underline or SlideEffectKind.GrowWithColor;

    /// <summary>
    /// Says of effects how they take a shape's text, as PowerPoint does for shapes with text, charts and diagrams: effects of one build have one number, by which the list of builds says whether the text comes
    /// by paragraphs, and whether the shape has anything to see but its text.
    /// </summary>
    /// <param name="level">Down to which level paragraphs come by themselves; 0 for all at once, null for a shape that is moved whole.</param>
    public void Listed(XElement shape, bool shows, IReadOnlyList<XElement> effects, int? level)
    {
        var (isText, isGraphic) = (shape.Name.LocalName == "sp", shape.Name.LocalName == "graphicFrame" && PresentationDocument.KindOf(shape) is SlideShapeKind.Chart or SlideShapeKind.SmartArt && shape.Name.LocalName == "graphicFrame");
        var id = PresentationDocument.ShapeId(shape);
        foreach (var effect in effects)
            Time(effect)!.SetAttributeValue("grpId", null);
        var kind = KindOf(Time(effects[0])!);
        if (!isText && !isGraphic || kind is SlideEffectKind.FillColor or SlideEffectKind.LineColor || ClassOf(Time(effects[0])!) == SlideEffectClass.Media)
            return;
        var timing = Element(slide)!;
        var number = timing.Descendants(P + "par").Where(e => IsEffect(e) && !effects.Contains(e) && TargetOf(e) == id).Select(e => Time(e).Long("grpId") ?? -1).DefaultIfEmpty(-1).Max() + 1;
        foreach (var effect in effects)
        {
            var time = Time(effect)!;
            var said = time.Attributes().ToList();
            time.SetAttributeValue("grpId", number);
        }
        var entry = isGraphic ? new XElement(P + "bldGraphic", new XAttribute("spid", id), new XAttribute("grpId", number), new XElement(P + "bldAsOne"))
            : new XElement(P + "bldP", new XAttribute("spid", id), new XAttribute("grpId", number), level switch { null => null, 0 => new XAttribute("build", "allAtOnce"), _ => new XAttribute("build", "p") },
                level > 1 ? new XAttribute("bldLvl", level.Value) : null, shows && !OnLetters(kind) ? new XAttribute("animBg", 1) : null);
        var list = timing.Element(P + "bldLst");
        if (list == null)
        {
            list = new XElement(P + "bldLst");
            if (timing.Element(P + "tnLst") is { } nodes)
                nodes.AddAfterSelf(list);
            else
                timing.AddFirst(list);
        }
        // What was said of the build an effect had before it became another goes: PowerPoint refuses a list that names one twice.
        list.Elements().Where(e => (e.Long("spid"), e.Long("grpId") ?? 0) == (id, number)).Remove();
        if (list.Elements().LastOrDefault(e => (e.Long("spid") ?? 0, e.Long("grpId") ?? 0).CompareTo((id, number)) < 0) is { } before)
            before.AddAfterSelf(entry);
        else
            list.AddFirst(entry);
    }

    /// <summary>The time node of the sequence a click on an object starts, made where there is none.</summary>
    public XElement Triggered(uint trigger)
    {
        if (Others(slide).FirstOrDefault(s => TriggerOf(s) == trigger) is { } known)
            return known;
        var time = new XElement(P + "cTn", Id(), new XAttribute("restart", "whenNotActive"), new XAttribute("fill", "hold"), new XAttribute("evtFilter", "cancelBubble"), new XAttribute("nodeType", "interactiveSeq"),
            Begins(On("onClick", Shape(trigger))), new XElement(P + "endSync", new XAttribute("evt", "end"), new XAttribute("delay", 0), new XElement(P + "rtn", new XAttribute("val", "all"))), new XElement(P + "childTnLst"));
        var made = new XElement(P + "seq", new XAttribute("concurrent", 1), new XAttribute("nextAc", "seek"), time, new XElement(P + "nextCondLst", On("onClick", Shape(trigger))));
        var top = Top;
        if (top.Elements(P + "seq").LastOrDefault() is { } last)
            last.AddAfterSelf(made);
        else
            top.AddFirst(made);
        return time;
    }

    /// <summary>Lays a sequence anew after one of its effects changed: what waits for others waits as long as these take now.</summary>
    public void Settle(XElement sequence) => Lay(sequence, Effects(sequence));

    /// <summary>Puts an effect at a place of a sequence, out of the one it was in.</summary>
    /// <param name="index">Its place; null for the last.</param>
    public void Put(XElement effect, XElement? sequence, int? index)
    {
        var from = SequenceOf(effect);
        if (from != null && from != sequence)
            Lay(from, [.. Effects(from).Where(e => e != effect)]);
        if (effect.Parent != null && from != sequence)
            effect.Remove();
        if (sequence == null)
            return;
        var effects = Effects(sequence);
        effects.Remove(effect);
        effects.Insert(Math.Clamp(index ?? effects.Count, 0, effects.Count), effect);
        Lay(sequence, effects);
    }

    // ---- Copies

    /// <summary>
    /// Copies of the effects of an object for another, which they move as a whole. Measured of the Animation Painter: what has parts of a chart or a diagram come one after the other, or paragraphs, becomes one effect, and what
    /// plays a film or a sound is left out. Each begins as it did.
    /// </summary>
    /// <param name="from">The slide the object is on.</param>
    /// <param name="shows">Whether the other has anything to see but its text.</param>
    public void Paint(XElement from, uint shape, XElement onto, bool shows, Action<XElement> relate)
    {
        static XElement? Part(XElement effect) => effect.Descendants(P + "spTgt").Elements().FirstOrDefault();
        var builds = new HashSet<(string?, string?, string?)>();
        var effects = Effects(MainOf(from)).Concat(Others(from).Where(s => TriggerOf(s) != shape).SelectMany(Effects)).Where(e => TargetOf(e) == shape && ClassOf(Time(e)!) != SlideEffectClass.Media)
            .Where(e => Part(e) == null || Time(e) is var time && builds.Add(((string?)time!.Attribute("grpId"), (string?)time.Attribute("presetClass"), (string?)time.Attribute("presetID")))).ToList();
        foreach (var effect in effects)
        {
            var copy = Renumbered(effect);
            foreach (var aimed in copy.Descendants(P + "spTgt").Where(t => t.Long("spid") == shape))
            {
                aimed.SetAttributeValue("spid", PresentationDocument.ShapeId(onto));
                aimed.RemoveNodes();
            }
            relate(copy);
            Put(copy, Main, null);
            Listed(onto, shows, [copy], null);
        }
    }

    /// <summary>A copy of a node with time nodes of its own.</summary>
    XElement Renumbered(XElement node)
    {
        var copy = new XElement(node);
        var numbers = new Dictionary<string, string>();
        foreach (var time in copy.DescendantsAndSelf(P + "cTn").Where(t => t.Attribute("id") != null))
        {
            var id = Id();
            numbers[(string)time.Attribute("id")!] = id.Value;
            time.SetAttributeValue("id", id.Value);
        }
        foreach (var named in copy.Descendants(P + "tn").Where(t => numbers.ContainsKey((string?)t.Attribute("val") ?? "")))
            named.SetAttributeValue("val", numbers[(string)named.Attribute("val")!]);
        return copy;
    }

    /// <summary>
    /// Copies of the effects that move shapes, for copies of these shapes, on this slide or another. Measured of Duplicate: they come after all others in their order, each beginning as it did; one that a click
    /// on an object started begins with a click. What plays a film or a sound when it is clicked on itself does so for the copy.
    /// </summary>
    /// <param name="ids">The ids the shapes have, and those of their copies.</param>
    /// <returns>The copies, whose relationships are those of the slide they come from.</returns>
    public List<XElement> Copies(XElement from, IReadOnlyDictionary<string, uint> ids, Action<XElement> relate)
    {
        var copies = new List<XElement>();
        if (Element(from) is not { } timing)
            return copies;
        bool Its(XElement node) => ids.ContainsKey((string?)node.Descendants(P + "spTgt").FirstOrDefault()?.Attribute("spid") ?? "");
        XElement Copy(XElement node)
        {
            var copy = Renumbered(node);
            foreach (var aimed in copy.Descendants(P + "spTgt").Where(t => ids.ContainsKey((string?)t.Attribute("spid") ?? "")))
                aimed.SetAttributeValue("spid", ids[(string)aimed.Attribute("spid")!]);
            relate(copy);
            copies.Add(copy);
            return copy;
        }
        // Found before any is made, for the shapes may be copied on their own slide.
        var moved = Effects(MainOf(from)).Where(Its).Concat(Others(from).Where(s => TriggerOf(s) is { } by && !ids.ContainsKey(by.ToString(CultureInfo.InvariantCulture))).SelectMany(Effects).Where(Its)).ToList();
        var itself = Others(from).Where(s => TriggerOf(s) is { } by && ids.ContainsKey(by.ToString(CultureInfo.InvariantCulture)) && Effects(s).All(Its)).Select(s => s.Parent!).ToList();
        var media = timing.Descendants().Where(e => e.Name.LocalName is "video" or "audio" && e.Name.Namespace == P && e.Element(P + "cMediaNode") != null && e.Ancestors(P + "subTnLst").FirstOrDefault() == null && Its(e)).ToList();
        var builds = (timing.Element(P + "bldLst")?.Elements() ?? []).Where(b => ids.ContainsKey((string?)b.Attribute("spid") ?? "")).ToList();
        if (moved.Count > 0)
        {
            var made = moved.Select(Copy).ToList();
            foreach (var effect in made.Skip(Effects(MainOf(from)).Count(Its)))
                Time(effect)!.SetAttributeValue("nodeType", "clickEffect");
            var main = Main;
            Lay(main, [.. Effects(main), .. made]);
        }
        foreach (var node in itself.Concat(media))
            Top.Add(Copy(node));
        if (builds.Count > 0 && Element(slide) is { } changed)
        {
            var list = changed.Element(P + "bldLst");
            if (list == null)
                changed.Element(P + "tnLst")!.AddAfterSelf(list = new XElement(P + "bldLst"));
            list.Add(builds.Select(b =>
            {
                var copy = new XElement(b);
                copy.SetAttributeValue("spid", ids[(string)b.Attribute("spid")!]);
                return copy;
            }));
        }
        return copies;
    }
}
