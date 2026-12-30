using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace FreeSlate.Odf;

// Presentations and drawings: their pages in the order they have now, and on each what was moved, put in, written or taken away.
sealed partial class OdfMerge
{
    static XName Presentation(string name) => OdfNs.Presentation + name;
    static XName Svg(string name) => OdfNs.Svg + name;

    /// <summary>What says where a shape stands and how large it is.</summary>
    static readonly XName[] Spots = [Svg("x"), Svg("y"), Svg("width"), Svg("height"), Draw("transform"), Svg("x1"), Svg("y1"), Svg("x2"), Svg("y2")];

    /// <summary>The same as circles and ellipses may say it.</summary>
    static readonly XName[] Rounds = [Svg("cx"), Svg("cy"), Svg("r"), Svg("rx"), Svg("ry")];

    /// <summary>The shapes of a page or group in their order, those within links among them.</summary>
    static IEnumerable<XElement> ShapesIn(XElement holder) => holder.Elements().SelectMany(e => e.Name == Draw("a") ? ShapesIn(e) : IsShape(e) ? [e] : []);

    static bool IsShape(XElement e) => e.Name.Namespace == OdfNs.Dr3d || e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is not ("glue-point" or "layer-set" or "text-box" or "image" or "object" or "object-ole" or "enhanced-geometry" or "image-map" or "contour-polygon" or "contour-path" or "plugin");

    /// <summary>Carries over what was changed in the pages of a presentation or drawing. Their masters are what they were: nothing changes those.</summary>
    void Slides()
    {
        // The page styles and arrangements by the names the file has for them.
        foreach (var page in after.Looks.MasterPages)
        {
            if ((string?)page.Attribute(OdfMarks.Called) is { Length: > 0 } called && (string?)page.Attribute(Style("name")) is { } name)
                names[(Master, name, false)] = names[(Master, name, true)] = called;
        }
        foreach (var (name, arrangement) in after.Looks.SlideLayouts)
        {
            if ((string?)arrangement.Attribute(OdfMarks.Called) is { } called)
                names[(Slide, name, false)] = names[(Slide, name, true)] = called;
        }

        var (olds, news) = (before.Body.Elements(Draw("page")).ToList(), after.Body.Elements(Draw("page")).ToList());
        var owns = original.Body.Elements(Draw("page")).Where(p => p.Attribute(OdfMarks.Number) != null).ToDictionary(p => (string)p.Attribute(OdfMarks.Number)!, StringComparer.Ordinal);
        var known = olds.Where(p => p.Attribute(OdfMarks.Number) != null).GroupBy(p => (string)p.Attribute(OdfMarks.Number)!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        // Pages that are there twice now begin as what the one was.
        var pages = new Dictionary<XElement, XElement>(ReferenceEqualityComparer.Instance);
        foreach (var now in news)
        {
            if ((string?)now.Attribute(OdfMarks.Number) is not { } number || !owns.TryGetValue(number, out var own) || !known.ContainsKey(number))
                continue;
            if (!pages.ContainsValue(own))
                pages[now] = own;
            else
            {
                var copy = Copied(own);
                pages[now] = copy;
                own.AddAfterSelf(copy);
                Called(copy, (string?)now.Attribute(Draw("name")));
            }
        }
        var order = new List<XElement>();
        foreach (var now in news)
        {
            if (!pages.TryGetValue(now, out var own))
            {
                own = Import(now, master: false);
                Called(own, (string?)now.Attribute(Draw("name")));
            }
            else if (known[(string)now.Attribute(OdfMarks.Number)!] is var was && (string?)was.Attribute(OdfMarks.Print) != (string?)now.Attribute(OdfMarks.Print))
                Page(own, was, now);
            order.Add(own);
        }

        // Each comes behind the one before it.
        var first = original.Body.Elements(Draw("page")).FirstOrDefault();
        var end = first?.ElementsBeforeSelf().LastOrDefault() ?? original.Body.Elements().LastOrDefault(e => e.Name.LocalName.EndsWith("-decl", StringComparison.Ordinal));
        foreach (var gone in owns.Values.Where(p => !order.Contains(p)))
            gone.Remove();
        if (!original.Body.Elements(Draw("page")).SequenceEqual(order))
        {
            foreach (var page in order.Where(p => p.Parent != null))
                page.Remove();
            if (end != null)
                end.AddAfterSelf(order);
            else
                original.Body.AddFirst(order);
        }
    }

    /// <summary>Calls a new page what the document does, by a name no other page has.</summary>
    void Called(XElement page, string? name)
    {
        if (name == null)
            return;
        var others = original.Body.Elements(Draw("page")).Where(p => p != page).Select(p => (string?)p.Attribute(Draw("name"))).Concat(newPages).ToHashSet(StringComparer.Ordinal);
        var free = name;
        for (var i = 2; others.Contains(free); i++)
            free = name + "_" + Say(i);
        newPages.Add(free);
        page.SetAttributeValue(Draw("name"), free);
    }

    readonly List<string?> newPages = [];

    static readonly XName[] Known = [OdfNs.Xml + "id", Draw("id"), Text("id"), OdfNs.Form + "id"];

    /// <summary>A page once more: what is on it has ids of its own, and names one another by these.</summary>
    XElement Copied(XElement page)
    {
        var copy = new XElement(page);
        var fresh = new Dictionary<string, string>(StringComparer.Ordinal);
        // The points where connectors stick are numbered within their shapes.
        foreach (var element in copy.DescendantsAndSelf().Where(e => e.Name != Draw("glue-point")))
        {
            foreach (var name in Known)
            {
                if (element.Attribute(name) is not { Value.Length: > 0 } id)
                    continue;
                if (!fresh.TryGetValue(id.Value, out var free))
                {
                    var number = 1;
                    do
                        free = id.Value + "_" + Say(++number);
                    while (usedIds.Contains(free) || !newIds.Add(free));
                    fresh[id.Value] = free;
                }
                id.Value = free;
            }
        }
        foreach (var attribute in copy.DescendantsAndSelf().Attributes().Where(a => !Known.Contains(a.Name)))
        {
            if (attribute.Name == OdfNs.Smil + "targetElement" || attribute.Name == Draw("start-shape") || attribute.Name == Draw("end-shape") || attribute.Name == Draw("control") || attribute.Name == Text("continue-list"))
                attribute.Value = fresh.GetValueOrDefault(attribute.Value, attribute.Value);
            else if (attribute.Name == Draw("nav-order"))
                attribute.Value = string.Join(' ', attribute.Value.Split(' ').Select(id => fresh.GetValueOrDefault(id, id)));
        }
        return copy;
    }

    /// <summary>Carries over what was changed on a page.</summary>
    void Page(XElement own, XElement was, XElement now)
    {
        // Its pieces are the ones the numbers mean from now on: another page may have the same.
        foreach (var (holder, side) in new[] { (own, original), (was, before) })
        {
            foreach (var element in holder.DescendantsAndSelf())
            {
                if ((string?)element.Attribute(OdfMarks.Number) is { } number)
                    side.Numbered[number] = element;
            }
        }
        foreach (var group in now.DescendantsAndSelf().Where(e => e.Attribute(OdfMarks.Number) != null).GroupBy(e => (string)e.Attribute(OdfMarks.Number)!, StringComparer.Ordinal))
            owners[group.Key] = group.FirstOrDefault(Untouched) ?? group.First();

        static HashSet<string> Ids(XElement page) => [.. page.Descendants().SelectMany(e => new[] { (string?)e.Attribute(OdfNs.Xml + "id"), (string?)e.Attribute(Draw("id")), (string?)e.Attribute(Text("id")) }).OfType<string>()];
        var had = Ids(own);
        Reform(own, was, now, master: false, name => name == Draw("name") || Spots.Contains(name));
        Layer(own, was, now, own);

        // What was to move with something that has gone moves no longer.
        var left = Ids(own);
        foreach (var effect in own.Descendants().Where(e => e.Name.Namespace == OdfNs.Animation && (string?)e.Attribute(OdfNs.Smil + "targetElement") is { } target && had.Contains(target) && !left.Contains(target)).ToList())
        {
            for (var e = effect; e.Name.Namespace == OdfNs.Animation && e.Parent is { } parent && parent != own; e = parent)
            {
                e.Remove();
                if (parent.HasElements)
                    break;
            }
        }
        // Lines hold on to nothing that is not there.
        foreach (var line in own.Descendants(Draw("connector")))
        {
            foreach (var (hold, point) in new[] { ("start-shape", "start-glue-point"), ("end-shape", "end-glue-point") })
            {
                if ((string?)line.Attribute(Draw(hold)) is { } target && had.Contains(target) && !left.Contains(target))
                {
                    line.SetAttributeValue(Draw(hold), null);
                    line.SetAttributeValue(Draw(point), null);
                }
            }
        }
    }

    /// <summary>Carries over what was changed among the shapes of a page or group.</summary>
    void Layer(XElement own, XElement was, XElement now, XElement page)
    {
        // Several shapes may stand for one of the file, and some for none: what a page shows of its master.
        static string Key(XElement e) => (string?)e.Attribute(OdfMarks.Number) is { } number and not "0" ? number : "0" + (string?)e.Attribute(Presentation("class"));
        static Dictionary<string, List<XElement>> Grouped(IEnumerable<XElement> shapes) => shapes.GroupBy(Key, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        var (mine, olds, news) = (Grouped(ShapesIn(own)), Grouped(ShapesIn(was)), Grouped(ShapesIn(now)));
        static XElement Whole(XElement shape) => shape.Parent is { } around && around.Name == Draw("a") ? around : shape;
        bool Same(List<XElement> first, List<XElement> second) => first.Count == second.Count && first.Zip(second).All(x => Canon(x.First, before, master: false) == Canon(x.Second, after, master: false));

        XElement? last = null;
        foreach (var (key, shapes) in news)
        {
            var (old, there) = (olds.GetValueOrDefault(key), mine.GetValueOrDefault(key)?[0]);
            if (old != null && Same(old, shapes))
            {
                last = there ?? last;
                continue;
            }
            if (there != null && old is [var one] && shapes is [var fresh] && Shape(there, one, fresh, page))
            {
                last = there;
                continue;
            }
            // New, or another than what is there can become.
            if (old != null && there == null)
                Hide(page, key);
            foreach (var shape in shapes)
            {
                var made = Import(shape.Parent?.Name == Draw("a") ? shape.Parent : shape, master: false);
                if (there != null)
                    Whole(there).AddBeforeSelf(made);
                else if (last != null)
                    Whole(last).AddAfterSelf(made);
                else if (ShapesIn(own).FirstOrDefault() is { } first)
                    Whole(first).AddBeforeSelf(made);
                else
                    own.AddFirst(made);
                last = made.Name == Draw("a") ? made.Elements().First() : made;
            }
            if (there != null)
                Whole(there).Remove();
        }
        foreach (var key in olds.Keys.Where(k => !news.ContainsKey(k)))
        {
            if (mine.TryGetValue(key, out var gone))
                gone.ForEach(e => Whole(e).Remove());
            else
                Hide(page, key);
        }
    }

    /// <summary>Has a page no longer show what its master has for all pages: a date, a footer, a number.</summary>
    void Hide(XElement page, string key)
    {
        if (key switch { "0date-time" => "display-date-time", "0footer" => "display-footer", "0page-number" => "display-page-number", _ => null } is not { } shown)
            return;
        var name = (string?)page.Attribute(Draw("style-name"));
        if (original.Looks.Find("drawing-page", name, ofMaster: false) is not { } style)
            return;
        var copy = new XElement(style.Element);
        var properties = copy.Element(Style("drawing-page-properties"));
        if (properties == null)
            copy.Add(properties = new XElement(Style("drawing-page-properties")));
        properties.SetAttributeValue(Presentation(shown), "false");
        page.SetAttributeValue(Draw("style-name"), Automatic(copy, master: false));
    }

    /// <summary>
    /// Carries over what was changed in a shape for which the document written of it has two, one with its form and one with its words, since its
    /// words are bent or larger than it; false where it is more than its place and its words.
    /// </summary>
    bool Parted(XElement own, XElement was, XElement now)
    {
        static XElement? Speaking(XElement shape) => shape.DescendantsAndSelf().FirstOrDefault(e => e.Elements().Any(Paragraph));
        static List<XElement> Whole(XElement group) => [.. group.Elements().Where(IsShape)];
        var (olds, news) = (Whole(was), Whole(now));
        if (olds.Count is 0 or > 2 || olds.Count != news.Count || olds.Exists(e => e.Name == Draw("g")) || own.Name.Namespace == OdfNs.Dr3d || own.Attribute(Svg("x1")) != null)
            return false;
        var (said, says) = (Speaking(was), Speaking(now));
        // Nothing but where they stand and what they say.
        string Rest(XElement shape, XElement? speaking, Side side)
        {
            var copy = new XElement(shape);
            foreach (var (from, to) in shape.DescendantsAndSelf().Zip(copy.DescendantsAndSelf().ToList()))
            {
                if (from == speaking)
                    to.Elements().Where(e => Paragraph(e) || Holding(e)).Remove();
                if (IsShape(to))
                {
                    foreach (var spot in Spots)
                        to.SetAttributeValue(spot, null);
                }
            }
            foreach (var geometry in copy.Descendants(Draw("enhanced-geometry")).ToList())
                geometry.ReplaceWith(new XElement(geometry.Name, Form(geometry) ?? geometry.ToString(SaveOptions.DisableFormatting)));
            return Canon(copy, side, master: false);
        }
        if (Rest(was, said, before) != Rest(now, says, after))
            return false;
        if (Spots.Any(s => (string?)olds[0].Attribute(s) != (string?)news[0].Attribute(s)))
            Move(own, olds[0], news[0]);
        var there = Speaking(own) ?? own.Element(Draw("text-box")) ?? own;
        if (said != null && says != null && (string?)said.Attribute(OdfMarks.Print) is var print && (print == null || print != (string?)says.Attribute(OdfMarks.Print)))
        {
            foreach (var inner in there.Descendants().Where(e => e.Attribute(OdfMarks.Number) != null))
                used.Remove(inner);
            Story(there, said, says, master: false);
        }
        return said != null == (says != null);
    }

    /// <summary>Puts a shape where it is now, as large as it is now: turned, leant and mirrored the way the file says it, which may be another way than the document's.</summary>
    static void Move(XElement own, XElement was, XElement now)
    {
        var (first, second) = (OdfPlace.Of(was), OdfPlace.Of(now));
        double? Said(string name) => OdfUnits.Points((string?)own.Attribute(Svg(name)));
        var unit = UnitOf(own);
        string Length(double points) => Measured(points, unit);
        var turned = (string?)own.Attribute(Draw("transform")) is { Length: > 0 } said ? said : null;
        // As much larger as it has become where the file leans or stretches it, which the document cannot. All others are as large as in the document,
        // which has fitted those to their text that grow with it.
        var leant = turned != null && (turned.Contains("skew", StringComparison.Ordinal) || turned.Contains("scale", StringComparison.Ordinal) || turned.Contains("matrix", StringComparison.Ordinal));
        double Grown(string name, double from, double to)
        {
            var had = Said(name);
            var size = leant && had is { } said && from > 0 ? said * to / from : to;
            if (had == null && Math.Abs(to - from) > 0.005 || had is { } before && Math.Abs(size - before) > 0.005)
                own.SetAttributeValue(Svg(name), Length(size));
            return size;
        }
        var (width, height) = (Grown("width", first.Width, second.Width), Grown("height", first.Height, second.Height));
        var (left, top) = (Said("x") ?? 0, Said("y") ?? 0);
        foreach (var round in Rounds)
            own.SetAttributeValue(round, null);
        var middle = second.Middle;
        if (turned == null)
        {
            // One that reaches from one cell to another begins where it does now, however large these cells are in the program that wrote the file.
            var (wide, high) = second.Turn == 0 && now.Attribute(Table("end-cell-address")) != null ? (second.Width, second.Height) : (width, height);
            own.SetAttributeValue(Svg("x"), Length(middle.X - wide / 2));
            own.SetAttributeValue(Svg("y"), Length(middle.Y - high / 2));
            return;
        }
        var (x, y) = OdfMatrix.Parse(turned).Apply(left + width / 2, top + height / 2);
        own.SetAttributeValue(Draw("transform"), Pushed(turned, middle.X - x, middle.Y - y, unit));
    }

    /// <summary>What is done to a shape, with a push at its end.</summary>
    static string Pushed(string turned, double across, double down, string unit)
    {
        // The last thing done to it is to move it.
        var last = turned.LastIndexOf("translate", StringComparison.Ordinal);
        if (last >= 0 && turned.IndexOf(')', last) is var end && end >= 0 && end == turned.LastIndexOf(')'))
        {
            var moved = OdfMatrix.Parse(turned[last..]);
            (turned, across, down) = (turned[..last].TrimEnd(), across + moved.E, down + moved.F);
        }
        return $"{turned} translate ({Measured(across, unit)} {Measured(down, unit)})".TrimStart();
    }

    [GeneratedRegex("(?<=[0-9.])(?:cm|mm|in|pt)")]
    private static partial Regex Measure();

    /// <summary>The unit the file says the place of a shape in.</summary>
    static string UnitOf(XElement shape) => shape.Attributes().Where(a => Spots.Contains(a.Name)).Select(a => Measure().Match(a.Value)).FirstOrDefault(m => m.Success)?.Value ?? "pt";

    static string Measured(double points, string unit) => unit switch
    {
        "cm" => OdfUnits.Text(points * 2.54 / 72, 4) + "cm",
        "mm" => OdfUnits.Text(points * 25.4 / 72, 3) + "mm",
        "in" => OdfUnits.Text(points / 72, 5) + "in",
        _ => OdfUnits.Text(points, 4) + "pt",
    };

    /// <summary>
    /// A line of dimension is written as a group of lines with its words: where these are the same elsewhere, or longer, it goes from where it went to where they go.
    /// False where more was changed.
    /// </summary>
    bool Spanned(XElement own, XElement was, XElement now)
    {
        string Rest(XElement group, Side side)
        {
            var copy = new XElement(group);
            foreach (var element in copy.DescendantsAndSelf())
                element.Attributes().Where(a => Spots.Contains(a.Name) || Ending.Contains(a.Name)).Remove();
            // The box of its words says how large it is in its outline, too.
            foreach (var box in copy.Descendants(Draw("enhanced-geometry")).Where(g => (string?)g.Attribute(Draw("type")) == "rectangle"))
                box.Attributes().Where(a => a.Name == Svg("viewBox") || a.Name == Draw("text-areas") || a.Name == Draw("enhanced-path")).Remove();
            return Canon(copy, side, master: false);
        }
        if (Rest(was, before) != Rest(now, after))
            return false;
        // The box its lines fill.
        static (double Left, double Top, double Width, double Height)? Box(XElement group)
        {
            double[] All(string one, string other) => [.. group.Elements().Attributes().Where(a => a.Name == Svg(one) || a.Name == Svg(other)).Select(a => OdfUnits.Points(a.Value)).OfType<double>()];
            var (across, down) = (All("x1", "x2"), All("y1", "y2"));
            return across.Length == 0 || down.Length == 0 ? null : (across.Min(), down.Min(), across.Max() - across.Min(), down.Max() - down.Min());
        }
        if (Box(was) is not { } from || Box(now) is not { } to)
            return false;
        var unit = UnitOf(own);
        foreach (var (names, first, second, had, has) in new[] { (new[] { "x1", "x2" }, from.Left, to.Left, from.Width, to.Width), (["y1", "y2"], from.Top, to.Top, from.Height, to.Height) })
        {
            foreach (var name in names)
            {
                if (OdfUnits.Points((string?)own.Attribute(Svg(name))) is { } at)
                    own.SetAttributeValue(Svg(name), Measured(second + (at - first) * (had > 0.01 ? has / had : 1), unit));
            }
        }
        return true;
    }

    /// <summary>Carries over what was changed in a shape; false where it is one the file says in another way than the document could.</summary>
    bool Shape(XElement own, XElement was, XElement now, XElement page)
    {
        if (was.Name != now.Name)
            return false;
        if (own.Name == Draw("measure") && now.Name == Draw("g"))
            return Spanned(own, was, now);
        // For a scene in three dimensions there is a picture: that can be put elsewhere, and no more.
        if (own.Name == OdfNs.Dr3d + "scene")
        {
            if (now.Name != Draw("frame") || now.Attribute(Draw("transform")) != null
                || LookOf(before, "graphic", (string?)was.Attribute(Draw("style-name")), false) != LookOf(after, "graphic", (string?)now.Attribute(Draw("style-name")), false))
                return false;
            Move(own, was, now);
            return true;
        }
        if (Spots.Any(s => (string?)was.Attribute(s) != (string?)now.Attribute(s)))
        {
            // A line is said by its ends, all else by a box: the one cannot take what the other says.
            if (own.Attribute(Svg("x1")) != null != (now.Attribute(Svg("x1")) != null) || own.Name.Namespace == OdfNs.Dr3d || own.Name == Draw("connector") != (now.Name == Draw("connector")))
                return false;
            if (own.Name == Draw("connector") || now.Attribute(Svg("x1")) != null)
            {
                foreach (var spot in Spots.Concat(own.Name == Draw("connector") ? [Svg("d"), Svg("viewBox")] : []))
                    own.SetAttributeValue(spot, (string?)now.Attribute(spot));
            }
            else if (now.Name != Draw("g"))
                Move(own, was, now);
        }
        if (own.Name == Draw("control") && now.Name != own.Name)
        {
            // The first shape of a control drawn in parts is as large as the control.
            if (now.Name == Draw("g") && was.Elements().FirstOrDefault(IsShape) is { } first && now.Elements().FirstOrDefault(IsShape) is { } second && Spots.Any(s => (string?)first.Attribute(s) != (string?)second.Attribute(s)))
                Move(own, first, second);
            return Control(own, was, now);
        }
        if (own.Name == Draw("g") != (now.Name == Draw("g")))
            return now.Name == Draw("g") && Parted(own, was, now);
        Object(own, was, now, master: false, placed: now.Name != Draw("g"));
        // How far words are shrunk to their shape is worked out anew by every program: what it was before is not so any more.
        if (!ours)
            own.SetAttributeValue(OdfNs.Loext + "fit-to-size-font-scale", null);
        if (own.Element(Table("table")) is { } table && was.Element(Table("table")) is { } old && now.Element(Table("table")) is { } fresh && (string?)old.Attribute(OdfMarks.Print) != (string?)fresh.Attribute(OdfMarks.Print))
            Grid(table, old, fresh, master: false);
        if (now.Name == Draw("g"))
            Layer(own, was, now, page);
        return true;
    }

    /// <summary>A control is shown as shapes with its words, which are the form's: carries over what was changed in them.</summary>
    bool Control(XElement own, XElement was, XElement now)
    {
        static string Words(XElement shape) => string.Join("\n", shape.Descendants(Text("p")).Select(p => string.Concat(p.DescendantNodes().Select(n => n is XText t ? t.Value : n is XElement e && e.Name == Text("s") ? " " : "")).Replace('\u00A0', ' ')));
        var (old, fresh) = (Words(was), Words(now));
        if (old == fresh)
            return true;
        var id = (string?)own.Attribute(Draw("control"));
        if (original.Body.Descendants().FirstOrDefault(e => e.Name.Namespace == OdfNs.Form && ((string?)e.Attribute(OdfNs.Xml + "id") ?? (string?)e.Attribute(Form("id"))) == id) is not { } form)
            return false;
        return OdfPresentation.Tell(form, old, fresh);
    }
}
