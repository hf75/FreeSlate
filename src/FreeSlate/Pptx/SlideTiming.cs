using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx;

/// <summary>
/// The timing of a slide while it is changed (p:timing; ECMA-376 Part 1, 19.5): the tree of time nodes with the sequence the clicks step through (mainSeq), the sequences that begin with a click on an object, the
/// nodes of films and sounds. What is missing is made as PowerPoint makes it.
/// </summary>
sealed partial class SlideTiming
{
    static readonly XNamespace P = Ns.P;
    readonly XElement slide;
    long last;

    public SlideTiming(XElement slide)
    {
        this.slide = slide;
        last = slide.Descendants(P + "cTn").Select(e => e.Long("id") ?? 0).DefaultIfEmpty(0).Max();
    }

    /// <summary>The next number of a time node.</summary>
    XAttribute Id() => new("id", (++last).ToString(CultureInfo.InvariantCulture));

    static XElement? Element(XElement slide) => slide.Element(P + "timing");

    /// <summary>The nodes under the tree's root: the main sequence first, then what goes on beside it.</summary>
    XElement Top
    {
        get
        {
            var timing = Element(slide);
            if (timing == null)
            {
                timing = new XElement(P + "timing");
                if (slide.Element(P + "extLst") is { } extension)
                    extension.AddBeforeSelf(timing);
                else
                    slide.Add(timing);
            }
            var list = timing.Element(P + "tnLst");
            if (list == null)
                timing.AddFirst(list = new XElement(P + "tnLst"));
            var root = list.Elements(P + "par").FirstOrDefault()?.Element(P + "cTn");
            if (root == null)
                list.AddFirst(new XElement(P + "par", root = new XElement(P + "cTn", Id(), new XAttribute("dur", "indefinite"), new XAttribute("restart", "never"), new XAttribute("nodeType", "tmRoot"))));
            return Children(root);
        }
    }

    static XElement Children(XElement time)
    {
        var children = time.Element(P + "childTnLst");
        if (children == null)
        {
            children = new XElement(P + "childTnLst");
            if (time.Element(P + "subTnLst") is { } after)
                after.AddBeforeSelf(children);
            else
                time.Add(children);
        }
        return children;
    }

    static XElement Shape(uint shape) => new(P + "tgtEl", new XElement(P + "spTgt", new XAttribute("spid", shape)));

    static XElement Begins(params object?[] conditions) => new(P + "stCondLst", conditions);

    static XElement After(string delay) => new(P + "cond", new XAttribute("delay", delay));

    static XElement On(string evt, XElement target) => new(P + "cond", new XAttribute("evt", evt), new XAttribute("delay", 0), target);

    /// <summary>A node that runs others beside one another, a given time after it is reached.</summary>
    XElement Holder(string delay, params object[] children) => new(P + "par", new XElement(P + "cTn", Id(), new XAttribute("fill", "hold"), Begins(After(delay)), new XElement(P + "childTnLst", children)));

    /// <summary>What plays a film or a sound, or pauses it and has it go on: an effect like others.</summary>
    /// <param name="toggles">Whether it pauses what plays; else it plays from the beginning.</param>
    XElement Call(uint shape, bool toggles, double seconds, string node)
    {
        var effect = new XElement(P + "cTn", Id(), new XAttribute("presetID", toggles ? 2 : 1), new XAttribute("presetClass", "mediacall"), new XAttribute("presetSubtype", 0), new XAttribute("fill", "hold"),
            new XAttribute("nodeType", node), Begins(After("0")));
        var length = toggles ? 1 : Math.Max(1, (long)Math.Round(seconds * 1000));
        effect.Add(new XElement(P + "childTnLst", new XElement(P + "cmd", new XAttribute("type", "call"), new XAttribute("cmd", toggles ? "togglePause" : "playFrom(0.0)"),
            new XElement(P + "cBhvr", new XElement(P + "cTn", Id(), new XAttribute("dur", length), new XAttribute("fill", "hold")), Shape(shape)))));
        return new XElement(P + "par", effect);
    }

    /// <summary>
    /// Has a film or a sound play as one PowerPoint takes in does: when it is clicked on (measured: a click on a film pauses it, too, one on a sound plays it from the beginning again).
    /// </summary>
    public void Play(uint shape, bool video, double seconds)
    {
        var top = Top;
        var sequence = new XElement(P + "seq", new XAttribute("concurrent", 1), new XAttribute("nextAc", "seek"));
        var time = new XElement(P + "cTn", Id(), new XAttribute("restart", "whenNotActive"), new XAttribute("fill", "hold"), new XAttribute("evtFilter", "cancelBubble"), new XAttribute("nodeType", "interactiveSeq"),
            Begins(On("onClick", Shape(shape))), new XElement(P + "endSync", new XAttribute("evt", "end"), new XAttribute("delay", 0), new XElement(P + "rtn", new XAttribute("val", "all"))));
        sequence.Add(time);
        time.Add(new XElement(P + "childTnLst", Holder("0", Holder("0", Call(shape, video, seconds, "clickEffect")))));
        sequence.Add(new XElement(P + "nextCondLst", On("onClick", Shape(shape))));
        top.Add(sequence);
        var node = new XElement(P + "cMediaNode", new XAttribute("vol", 80000), new XElement(P + "cTn", Id(), new XAttribute("fill", "hold"), new XAttribute("display", 0), Begins(After("indefinite")),
            video ? null : new XElement(P + "endCondLst", On("onStopAudio", new XElement(P + "tgtEl", new XElement(P + "sldTgt"))))), Shape(shape));
        top.Add(new XElement(P + (video ? "video" : "audio"), node));
    }

    /// <summary>The node that says how a film or a sound plays; null where the slide has none for it.</summary>
    public static XElement? Media(XElement slide, uint shape) =>
        Element(slide)?.Descendants(P + "cMediaNode").FirstOrDefault(m => m.Element(P + "tgtEl")?.Element(P + "spTgt").Long("spid") == shape && m.Parent?.Name.LocalName is "video" or "audio");
}
