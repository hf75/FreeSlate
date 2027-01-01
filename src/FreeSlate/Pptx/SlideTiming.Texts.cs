using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pptx;

/// <summary>What the dialog of an effect sets beside its movements: texts taken letter by letter, a bounce at the end, what comes after it, its sound. Measured of PowerPoint 365's object model.</summary>
sealed partial class SlideTiming
{
    public static XElement TimeOf(XElement effect) => Time(effect)!;

    static string Written(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);

    // ---- Letters

    /// <summary>Puts a child of a time node where the schema has it, in place of the one there is.</summary>
    static void PutIn(XElement time, string name, XElement? child)
    {
        time.Element(P + name)?.Remove();
        if (child == null)
            return;
        string[] order = ["stCondLst", "endCondLst", "endSync", "iterate", "childTnLst", "subTnLst"];
        var rank = Array.IndexOf(order, name);
        if (time.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) < rank) is { } before)
            before.AddAfterSelf(child);
        else
            time.AddFirst(child);
    }

    /// <summary>Has an effect take letters one by one where its kind does so by itself.</summary>
    public void Spell(XElement time, SlideEffectKind kind) => PutIn(time, "iterate", ByLetters(kind));

    /// <summary>How long an effect waits for each letter or word, in thousandths of a second.</summary>
    public static double Spelling(XElement time) => time.Element(P + "iterate") is not { } steps || (string?)steps.Attribute("type") is not ("lt" or "wd") ? 0
        : steps.Element(P + "tmAbs") is { } apart ? Milliseconds((string?)apart.Attribute("val")) : Dml.Number(steps.Element(P + "tmPct"), "val", 0) / 100000 * (Once(time) is var once && double.IsInfinity(once) ? 0 : once);

    /// <summary>Has an effect take a text whole, by words or by letters.</summary>
    /// <param name="delay">How long it waits for each; null for what PowerPoint takes: a tenth of the effect's time, and of one that takes none 75 thousandths for a letter and 300 for a word.</param>
    public static void Spelled(XElement time, string? type, double? delay)
    {
        if (type == null)
        {
            PutIn(time, "iterate", null);
            return;
        }
        var once = Once(time);
        var timed = once is > 1 and < double.PositiveInfinity && (delay == null || time.Element(P + "iterate")?.Element(P + "tmAbs") == null);
        var wait = delay == null && timed ? new XElement(P + "tmPct", new XAttribute("val", 10000))
            : delay is { } each && timed && each <= once ? new XElement(P + "tmPct", new XAttribute("val", Dml.Text(each / once * 100000))) : new XElement(P + "tmAbs", new XAttribute("val", Dml.Text(delay ?? (type == "wd" ? 300 : 75))));
        PutIn(time, "iterate", new XElement(P + "iterate", new XAttribute("type", type), wait));
    }

    /// <summary>Has the movements of an effect bounce during a part of their time at the end, in hundred thousandths of it; null for not at all.</summary>
    public static void Bounces(XElement time, string? part)
    {
        time.SetAttributeValue(P14 + "presetBounceEnd", part);
        foreach (var moves in time.Element(P + "childTnLst")?.Elements().Where(e => e.Name.LocalName is "anim" or "animMotion" or "animRot" or "animScale") ?? [])
            moves.SetAttributeValue(P14 + "bounceEnd", part);
    }

    // ---- What comes after

    /// <summary>What dims or hides the object of an effect once it is over.</summary>
    public static XElement? Ending(XElement time) => time.Element(P + "subTnLst")?.Elements().FirstOrDefault(e => e.Element(P + "cBhvr")?.Element(P + "cTn").Bool("afterEffect") == true);

    static XElement After(XElement time)
    {
        var after = time.Element(P + "subTnLst");
        if (after == null)
            time.Add(after = new XElement(P + "subTnLst"));
        return after;
    }

    static void Emptied(XElement time, string name) => time.Elements(P + name).Where(e => !e.HasElements).Remove();

    public void End(XElement time, EffectEnding ending, StyleColor color)
    {
        Ending(time)?.Remove();
        if (ending != EffectEnding.Stays)
        {
            var target = new XElement(Target(time.Parent!)?.Parent ?? throw new InvalidOperationException("The effect moves no object."));
            var node = new XElement(P + "cTn", new XAttribute("dur", 1), new XAttribute("fill", "hold"), new XAttribute("display", 0), new XAttribute("masterRel", ending == EffectEnding.Hides ? "sameClick" : "nextClick"), new XAttribute("afterEffect", 1),
                ending == EffectEnding.Hides ? Begins(Of("end", time)) : null);
            XElement Behavior(string attribute) => new(P + "cBhvr", new XAttribute("override", "childStyle"), node, target, new XElement(P + "attrNameLst", new XElement(P + "attrName", attribute)));
            After(time).AddFirst(ending == EffectEnding.Dims
                ? new XElement(P + "animClr", new XAttribute("clrSpc", "rgb"), new XAttribute("dir", "cw"), Behavior("ppt_c"), new XElement(P + "to", ShapeColors.Color(color)))
                : new XElement(P + "set", Behavior("style.visibility"), new XElement(P + "to", new XElement(P + "strVal", new XAttribute("val", "hidden")))));
        }
        Emptied(time, "subTnLst");
    }

    /// <summary>The condition that another node begins or ends.</summary>
    static XElement Of(string evt, XElement time) => new(P + "cond", new XAttribute("evt", evt), new XAttribute("delay", 0), new XElement(P + "tn", new XAttribute("val", (string?)time.Attribute("id") ?? "")));

    public static XElement? SoundOf(XElement time) => time.Element(P + "subTnLst")?.Elements(P + "audio").Descendants(P + "sndTgt").FirstOrDefault();

    public void Sounds(XElement time, (string Relationship, string Name)? sound)
    {
        time.Element(P + "subTnLst")?.Elements(P + "audio").Where(a => a.Descendants(P + "sndTgt").Any()).Remove();
        if (sound is var (relationship, name))
        {
            After(time).Add(new XElement(P + "audio", new XElement(P + "cMediaNode", new XElement(P + "cTn", new XAttribute("display", 0), new XAttribute("masterRel", "sameClick"), Begins(Of("begin", time)),
                new XElement(P + "endCondLst", On("onStopAudio", new XElement(P + "tgtEl", new XElement(P + "sldTgt"))))), new XElement(P + "tgtEl", new XElement(P + "sndTgt", new XAttribute(Ns.R + "embed", relationship), new XAttribute("name", name))))));
        }
        Emptied(time, "subTnLst");
    }
}
