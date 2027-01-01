using System.Xml.Linq;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Pptx;

/// <summary>
/// The effects of a sequence as the list PowerPoint's animation pane shows, and the time nodes the file groups them in (measured of files of PowerPoint 365): a group for each click, in it one for the effects
/// that run together and one more for each that waits for those before it, which begins when the longest of these ends.
/// </summary>
sealed partial class SlideTiming
{
    /// <summary>The sequence the clicks on the slide step through: its time node, null where the slide has none.</summary>
    public static XElement? MainOf(XElement slide) => Element(slide)?.Descendants(P + "cTn").FirstOrDefault(e => (string?)e.Attribute("nodeType") == "mainSeq");

    /// <summary>The time nodes of the sequences that begin with a click on an object.</summary>
    public static IEnumerable<XElement> Others(XElement slide) => Element(slide)?.Descendants(P + "cTn").Where(e => (string?)e.Attribute("nodeType") == "interactiveSeq") ?? [];

    /// <summary>The time node of the main sequence, made where there is none.</summary>
    public XElement Main
    {
        get
        {
            if (MainOf(slide) is { } known)
                return known;
            var top = Top;
            XElement Step(string name, string evt) => new(P + name, On(evt, new XElement(P + "tgtEl", new XElement(P + "sldTgt"))));
            var time = new XElement(P + "cTn", Id(), new XAttribute("dur", "indefinite"), new XAttribute("nodeType", "mainSeq"), new XElement(P + "childTnLst"));
            top.AddFirst(new XElement(P + "seq", new XAttribute("concurrent", 1), new XAttribute("nextAc", "seek"), time, Step("prevCondLst", "onPrev"), Step("nextCondLst", "onNext")));
            return time;
        }
    }

    static XElement? Time(XElement? node) => node?.Element(P + "cTn");

    static bool IsEffect(XElement node) => node.Name == P + "par" && Time(node) is { } time && (time.Attribute("presetClass") != null || (string?)time.Attribute("nodeType") is "clickEffect" or "withEffect" or "afterEffect");

    /// <summary>The effects of a sequence in their order: the nodes that hold them.</summary>
    public static List<XElement> Effects(XElement? sequence)
    {
        var effects = new List<XElement>();
        void Take(XElement? time)
        {
            foreach (var node in time?.Element(P + "childTnLst")?.Elements() ?? [])
            {
                if (IsEffect(node))
                    effects.Add(node);
                else if (node.Name == P + "par")
                    Take(Time(node));
            }
        }
        Take(sequence);
        return effects;
    }

    /// <summary>How an effect begins, by the kind of its node: with a click, with or after the one before.</summary>
    public static string Start(XElement effect) => (string?)Time(effect)?.Attribute("nodeType") is { } kind && kind is "withEffect" or "afterEffect" ? kind : "clickEffect";

    static double Milliseconds(string? value) => value == "indefinite" ? double.PositiveInfinity : SlideShow.TimeOffset(value) ?? 0;

    static double Delay(XElement? time) => Milliseconds((string?)time?.Element(P + "stCondLst")?.Elements(P + "cond").FirstOrDefault()?.Attribute("delay"));

    /// <summary>How long a time node lasts with all it holds, repeated and run backwards as it says.</summary>
    static double Length(XElement? time)
    {
        if (time == null)
            return 0;
        double length = 0;
        if (time.Attribute("dur") is { } said)
            length = Milliseconds(said.Value);
        else
        {
            foreach (var child in time.Element(P + "childTnLst")?.Elements() ?? [])
            {
                if ((Time(child) ?? Time(child.Element(P + "cBhvr"))) is { } inner)
                    length = Math.Max(length, Delay(inner) + Length(inner));
            }
        }
        if (time.Bool("autoRev") == true)
            length *= 2;
        if ((string?)time.Attribute("repeatCount") is { } count)
            length *= Milliseconds(count) / 1000;
        if ((string?)time.Attribute("repeatDur") is { } during)
            length = time.Attribute("repeatCount") != null ? Math.Min(length, Milliseconds(during)) : Milliseconds(during);
        return length;
    }

    /// <summary>When an effect ends, counted from the beginning of its group: one that takes a text letter by letter or word by word runs for the last of them, too (measured: spaces do not count).</summary>
    double Ends(XElement effect)
    {
        var time = Time(effect)!;
        var length = Length(time);
        if (time.Element(P + "iterate") is { } steps && (string?)steps.Attribute("type") is "lt" or "wd" && TextOf(effect) is { } text)
        {
            var count = (string?)steps.Attribute("type") == "lt" ? text.Count(c => !char.IsWhiteSpace(c)) : text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Length;
            var step = steps.Element(P + "tmAbs") is { } apart ? Milliseconds((string?)apart.Attribute("val")) : Dml.Number(steps.Element(P + "tmPct"), "val", 0) / 100000 * length;
            length += Math.Max(0, count - 1) * step;
        }
        return Delay(time) + length;
    }

    /// <summary>The text an effect moves: that of its shape, or of the paragraphs it names.</summary>
    string? TextOf(XElement effect)
    {
        if (effect.Descendants(P + "spTgt").FirstOrDefault() is not { } target || target.Long("spid") is not { } id)
            return null;
        var body = slide.Descendants(P + "sp").FirstOrDefault(s => s.Element(P + "nvSpPr")?.Element(P + "cNvPr").Long("id") == id)?.Element(P + "txBody");
        var paragraphs = body?.Elements(Ns.A + "p").Select(p => SlideWords.Read(new XElement(P + "txBody", new XElement(p)))).ToList();
        if (paragraphs != null && target.Element(P + "txEl")?.Element(P + "pRg") is { } range)
            paragraphs = [.. paragraphs.Skip((int)Math.Clamp(range.Long("st") ?? 0, 0, 1 << 20)).Take((int)Math.Clamp((range.Long("end") ?? 0) - (range.Long("st") ?? 0) + 1, 0, 1 << 20))];
        return paragraphs == null ? null : string.Join('\n', paragraphs);
    }

    /// <summary>
    /// Puts effects into a sequence in an order, grouped by how each begins. The groups that were there stay as far as they hold the same effects first; one that waits begins when those before it have ended.
    /// </summary>
    public void Lay(XElement sequence, IReadOnlyList<XElement> effects)
    {
        var isMain = (string?)sequence.Attribute("nodeType") == "mainSeq";
        XElement? Group(XElement effect, int up)
        {
            var node = effect;
            for (var i = 0; i < up && node != null; i++)
                node = node.Parent?.Name == P + "childTnLst" && node.Parent.Parent?.Parent is { } holder && holder.Name == P + "par" ? holder : null;
            return node == effect ? null : node;
        }
        var known = effects.Select(e => (Click: Group(e, 2), Inner: Group(e, 1))).ToList();
        var used = new HashSet<XElement>();
        XElement Holds(XElement? had, string delay, bool begins)
        {
            var holder = had != null && used.Add(had) ? had : null;
            holder ??= new XElement(P + "par", new XElement(P + "cTn", Id(), new XAttribute("fill", "hold"), Begins(After(delay))));
            // One that still hangs somewhere would be copied when it is put elsewhere.
            if (holder.Parent != null)
                holder.Remove();
            var time = Time(holder)!;
            time.Elements(P + "childTnLst").Remove();
            time.Add(new XElement(P + "childTnLst"));
            var conditions = time.Element(P + "stCondLst");
            if (conditions == null)
                time.AddFirst(conditions = Begins());
            conditions.ReplaceNodes(After(delay), begins ? new XElement(P + "cond", new XAttribute("evt", "onBegin"), new XAttribute("delay", 0), new XElement(P + "tn", new XAttribute("val", (string?)sequence.Attribute("id") ?? "2"))) : null);
            return holder;
        }
        var clicks = new List<XElement>();
        XElement? inner = null;
        double at = 0, ends = 0;
        for (var i = 0; i < effects.Count; i++)
        {
            var start = Start(effects[i]);
            if (effects[i].Parent != null)
                effects[i].Remove();
            if (start == "clickEffect" || clicks.Count == 0)
            {
                // The first group of a sequence that a click on an object begins runs with this click.
                clicks.Add(Holds(known[i].Click, isMain || clicks.Count > 0 ? "indefinite" : "0", isMain && start != "clickEffect"));
                inner = null;
                (at, ends) = (0, 0);
            }
            if (inner == null || start == "afterEffect" && Time(inner)!.Element(P + "childTnLst")!.HasElements)
            {
                at = inner == null ? 0 : at + ends;
                ends = 0;
                inner = Holds(known[i].Inner, double.IsInfinity(at) ? "indefinite" : Dml.Text(at), false);
                Time(clicks[^1])!.Element(P + "childTnLst")!.Add(inner);
            }
            Time(inner)!.Element(P + "childTnLst")!.Add(effects[i]);
            ends = Math.Max(ends, Ends(effects[i]));
        }
        Children(sequence).ReplaceNodes(clicks);
        if (effects.Count == 0)
            Emptied(sequence);
    }

    /// <summary>Takes a sequence without effects away, and the timing where nothing else is in it.</summary>
    void Emptied(XElement sequence)
    {
        var list = sequence.Parent?.Parent;
        sequence.Parent?.Remove();
        if (list is { } top && top.Name == P + "childTnLst" && !top.HasElements && Element(slide) is { } timing)
            timing.Remove();
    }

    // ---- Films and sounds in the main sequence

    /// <summary>The effect of the main sequence that plays a film or a sound; null for none.</summary>
    public static XElement? Playing(XElement slide, uint shape) => Effects(MainOf(slide)).FirstOrDefault(e => (string?)Time(e)?.Attribute("presetClass") == "mediacall"
        && e.Descendants(P + "cmd").Any(c => ((string?)c.Attribute("cmd"))?.StartsWith("playFrom", StringComparison.Ordinal) == true) && e.Descendants(P + "spTgt").FirstOrDefault().Long("spid") == shape);

    /// <summary>Has a film or a sound play in the main sequence: as soon as the slide shows, with a click that comes after all others, or not there at all.</summary>
    /// <param name="node">How it begins; null to take it away.</param>
    public void Play(uint shape, string? node, double seconds)
    {
        var had = Playing(slide, shape);
        if (had == null && node == null)
            return;
        var main = Main;
        var effects = Effects(main);
        if (had != null)
            effects.Remove(had);
        if (node == "clickEffect")
            effects.Add(Call(shape, false, seconds, node));
        else if (node != null)
            effects.Insert(0, Call(shape, false, seconds, node));
        Lay(main, effects);
        Finish();
    }
}
