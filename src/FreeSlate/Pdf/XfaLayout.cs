using System.Globalization;
using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed record XfaSheet(double Width, double Height)
{
    public List<XfaBox> Boxes { get; } = [];
}

sealed record XfaBox(XElement Source, string? Bound, double X, double Y, double W, double H,
    XfaPicture? Picture = null, XfaInstance? Instance = null,string? Fragment = null);

// XFA 3.3, Measurements and Layout. XFA uses inches for unitless lengths and
// top-left coordinates. Keep these coordinates until painting the PDF scene.
static class Xfa
{
    public static string Attr(XElement? node, string key) => node?.Attribute(key)?.Value ?? "";
    public static XElement? Child(XElement? node, string key) => node?.Elements().FirstOrDefault(e => e.Name.LocalName == key);
    public static bool Hidden(XElement? node) => Attr(node, "presence") is "hidden" or "inactive";
    public static bool Visible(XElement? node) => !Hidden(node) && Attr(node, "presence") != "invisible";
    public static int Number(XElement? node, string key, int fallback = 0)
        => int.TryParse(Attr(node, key), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? n : fallback;

    public static double Points(string text, double fallback = 0)
    {
        if (text.Length == 0) return fallback;
        var s = text.AsSpan().Trim();
        int i = s.Length;
        while (i > 0 && char.IsAsciiLetter(s[i - 1])) i--;
        if (!double.TryParse(s[..i], NumberStyles.Float, CultureInfo.InvariantCulture, out double n)) return fallback;
        n *= s[i..] switch
        {
            "in" or "" => 72, "mm" => 72 / 25.4, "cm" => 72 / 2.54,
            "pt" => 1, "pc" => 12, "px" => .75, _ => double.NaN
        };
        return double.IsFinite(n) && Math.Abs(n) <= 1e6 ? Math.Round(n, 9) : fallback;
    }

    public static double Length(XElement? node, string key, double fallback = 0) => Points(Attr(node, key), fallback);
    public static double FontSize(XElement node) => Math.Clamp(Length(Child(node, "font"), "size", 10), 1, 2000);
    public static XElement? Value(XElement node) => Child(node, "value")?.Elements().FirstOrDefault();
    public static (double L, double T, double R, double B) Insets(XElement? node)
    {
        var margin = Child(node, "margin");
        return (Length(margin, "leftInset"), Length(margin, "topInset"),
            Length(margin, "rightInset"), Length(margin, "bottomInset"));
    }
}

/// <summary>Non-scripted template/data merge and pagination. Bind only to values
/// admitted by the same password filter as PdfDocument.XfaValues.</summary>
sealed partial class XfaLayout(XfaMerge merge, double defaultWidth, double defaultHeight,Interpreter metrics,
    Func<XfaInstance,string?>? lookup = null)
{
    readonly XElement template = merge.Root.Source;

    sealed class Part(XfaInstance instance)
    {
        public readonly XfaInstance Instance = instance;
        public readonly XElement Source = instance.Source;
        public readonly List<Part> Children = [];
        public string? Bound;
        public XfaPicture? Picture;
        public double X, Y, W, H;
        public string[]? Lines;
        public double LineHeight,LineExtra;
    }

    readonly Dictionary<XElement, long> costs = [];
    readonly Dictionary<(XElement, string?), XfaPicture?> pictures = [];
    readonly List<XfaSheet> pages = [];
    XElement[] masters = [];
    XElement[][] regions = [];
    readonly Dictionary<string, (int Master, int Region)?> targets = new(StringComparer.Ordinal);
    int masterIndex, masterUses, count;
    int currentMaster, currentRegion;
    long remaining = 32 * 1024 * 1024;
    double left, top, width, height, cursor;
    readonly record struct Transition(string Kind, string Target, bool StartNew);
    Transition? breakPending;
    public bool SkippedImages { get; private set; }

    static InvalidDataException Limit() => new("XFA layout limit.");

    // Count repeated metadata as well as output. A small input can expand into a
    // large document via nested occur elements or a long value bound repeatedly.
    void Charge(XElement node, string? bound)
    {
        if (!costs.TryGetValue(node, out long cost))
        {
            foreach (var e in node.DescendantsAndSelf())
            {
                cost += 32;
                foreach (var a in e.Attributes()) cost += a.Value.Length;
                foreach (var t in e.Nodes().OfType<XText>()) cost += t.Value.Length;
            }
            costs[node] = cost;
        }
        remaining -= cost + (bound?.Length ?? 0);
        if (++count > 100000 || remaining < 0 || bound?.Length > 64000 && !XfaPicture.Applies(node)) throw Limit();
    }

    static bool Container(XElement e) => e.Name.LocalName is "subform" or "subformSet" or "exclGroup" or "area";

    static string FlowLayout(XfaInstance instance)
    {
        while (instance.Source.Name.LocalName == "subformSet" && instance.Parent != null) instance = instance.Parent;
        return instance.Source.Name.LocalName == "template" ? "tb" : Attr(instance.Source,"layout");
    }

    Part Measure(XfaInstance instance,double available,string[]? columns = null)
    {
        var node = instance.Source;
        string? bound = instance.Private ? null : lookup?.Invoke(instance) ?? instance.Bound;
        if (instance != merge.Root) Charge(node,bound);
        var part = new Part(instance) { Bound = bound };
        var m = Insets(node);
        bool autoWidth = node.Attribute("w") == null;
        part.W = Math.Max(0, Length(node, "w", available));
        double inner = Math.Max(0, part.W - m.L - m.R), natural = 0, right = 0;
        if (Container(node) || node == template || node.Name.LocalName == "pageArea")
        {
            string layout = FlowLayout(instance);
            string[]? table = layout == "table" ? Attr(node, "columnWidths").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries) : null;
            bool row = layout is "row" or "rl-row", wrap = layout is "lr-tb" or "rl-tb";
            double x = 0, y = 0;
            int column = 0;
            foreach (var next in instance.Children)
            {
                var child = next.Source;
                if (next.DisplayHidden) continue;
                double space = inner;
                if (row && columns != null && column < columns.Length)
                {
                    int span = Number(child, "colSpan", 1);
                    int n = span == -1 ? columns.Length - column : Math.Clamp(span, 1, columns.Length - column);
                    space = 0;
                    for (int i = 0; i < n; i++)
                        space += Points(columns[column + i], (inner - x) / (columns.Length - column));
                    column += n;
                }
                var item = Measure(next, space, table);
                if (row || wrap)
                {
                    if (wrap && x > 0 && x + item.W > inner + .001) { x = 0; y = natural; }
                    item.X = layout.StartsWith("rl-", StringComparison.Ordinal) ? inner - x - item.W : x;
                    item.Y = y;
                    x += item.W;
                }
                else if (layout is "tb" or "table")
                {
                    item.Y = natural;
                    item.X = Attr(child, "hAlign") switch
                    {
                        "center" => (inner - item.W) / 2, "right" => inner - item.W, _ => 0
                    };
                }
                else
                {
                    string anchor = Attr(child, "anchorType");
                    item.X = Length(child, "x") - (anchor switch
                    {
                        "topRight" or "middleRight" or "bottomRight" => item.W,
                        "topCenter" or "middleCenter" or "bottomCenter" => item.W / 2, _ => 0
                    });
                    item.Y = Length(child, "y") - (anchor.StartsWith("bottom", StringComparison.Ordinal) ? item.H :
                        anchor.StartsWith("middle", StringComparison.Ordinal) ? item.H / 2 : 0);
                }
                natural = Math.Max(natural, item.Y + item.H);
                right = Math.Max(right, item.X + item.W);
                item.X += m.L;
                item.Y += m.T;
                part.Children.Add(item);
            }
            if (node.Name.LocalName == "exclGroup") SelectMember(part);
            if (autoWidth && right > 0 && layout == "position") part.W = right + m.L + m.R;
        }
        else
        {
            var value = Value(node);
            if (XfaPicture.Applies(node))
            {
                if (!pictures.TryGetValue((node, bound), out var image))
                    pictures[(node, bound)] = image = XfaPicture.Read(node, bound);
                part.Picture = image;
                if (image == null) SkippedImages = true;
                else
                {
                    if (autoWidth) part.W = image.W + m.L + m.R;
                    natural = autoWidth ? image.H : image.H * inner / image.W;
                }
            }
            else if (value?.Name.LocalName is not ("rectangle" or "arc" or "line"))
            {
                var text = bound ?? value?.Value ?? "";
                if (text.Length > 64000) throw Limit();
                natural = TextHeight(part,text,inner);
            }
        }
        part.W = Math.Max(part.W, Length(node, "minW"));
        part.H = Math.Max(Length(node, "minH"), Length(node, "h", natural + m.T + m.B));
        if (part.W > 1e6 || part.H > 1e8) throw Limit();
        return part;
    }

    // XFA 3.3, exclGroup. The group's scalar value selects a member by its
    // first item. The second item, when present, is that member's off value.
    static void SelectMember(Part group)
    {
        bool selected = false;
        foreach (var member in group.Children)
        {
            var ui = Child(member.Source, "ui");
            if (Child(ui, "checkButton") == null || Child(ui, "passwordEdit") != null) continue;
            var items = Child(member.Source, "items")?.Elements().Take(2).ToArray();
            string on = items?.FirstOrDefault()?.Value ?? "1";
            string off = items?.ElementAtOrDefault(1)?.Value ?? "0";
            string? value = group.Bound ?? member.Bound ?? Value(member.Source)?.Value;
            if (!selected && on.Length > 0 && value == on)
            {
                selected = true;
                member.Bound = on;
            }
            else member.Bound = off;
        }
    }

    void EnterRegion(int index)
    {
        currentRegion = index;
        var area = regions.ElementAtOrDefault(currentMaster)?.ElementAtOrDefault(index);
        left = Length(area, "x");
        top = Length(area, "y");
        width = Length(area, "w", pages[^1].Width - left);
        height = Length(area, "h", pages[^1].Height - top);
        if (width <= 0 || height <= 0) throw Limit();
        cursor = 0;
    }

    void NewPage(int? requestedMaster = null, int region = 0,bool blank = false)
    {
        if (pages.Count >= 2000) throw Limit();
        if (Qualified && requestedMaster == null)
        {
            int number = pages.Count+1;
            requestedMaster = finalPage == number ? finalMaster :
                QualifiedMaster(number,blank) ?? throw new InvalidDataException("No matching XFA master page.");
        }
        if (requestedMaster is int index && index != masterIndex) { masterIndex = index; masterUses = 0; }
        currentMaster = masterIndex;
        var master = masters.ElementAtOrDefault(masterIndex);
        if (!Qualified && master != null && masterIndex + 1 < masters.Length)
        {
            int max = Number(Child(master, "occur"), "max", 1);
            if (max >= 0 && ++masterUses >= max) { masterIndex++; masterUses = 0; }
        }
        var medium = Child(master, "medium");
        double w = Length(medium, "short", defaultWidth), h = Length(medium, "long", defaultHeight);
        if (Attr(medium, "orientation") == "landscape") (w, h) = (h, w);
        if (w <= 0 || h <= 0) throw Limit();
        pages.Add(new(w, h));
        EnterRegion(region);
        if (master != null)
        {
            Place(Measure(merge.Masters[master], w), 0, 0);
        }
    }

    void Place(Part part, double x, double y)
    {
        if (!part.Instance.DisplayVisible) return;
        if (part.Picture != null || Child(part.Source, "border") != null ||
            part.Source.Name.LocalName == "field" && (!XfaPicture.Applies(part.Source) || Child(part.Source, "caption") != null) ||
            part.Source.Name.LocalName == "draw" && (part.Bound != null && Value(part.Source) == null || Value(part.Source)?.Name.LocalName is
                "rectangle" or "arc" or "line" or "text" or "exData" or "integer" or "decimal" or
                "float" or "boolean" or "date" or "time" or "dateTime"))
            pages[^1].Boxes.Add(new(part.Source, part.Bound, x, y, part.W, part.H, part.Picture, part.Instance));
        foreach (var child in part.Children) Place(child, x + child.X, y + child.Y);
    }

    static Transition? Break(Part part, string when)
    {
        var node = part.Source;
        string tag = when == "before" ? "breakBefore" : "breakAfter";
        foreach (var split in node.Elements().Where(e => e.Name.LocalName == tag))
        {
            // A conditional break requires a successful decision for this exact
            // occurrence. An inactive script never causes a page advance.
            if (Child(split, "script") != null && part.Instance.EnabledBreaks?.Contains(split) != true) continue;
            string kind = Attr(split, "targetType");
            if (kind is "pageArea" or "contentArea" or "pageOdd" or "pageEven")
                return new(kind, Attr(split, "target").Trim(), Attr(split, "startNew") == "1");
        }
        var legacy = Child(node, "break");
        return Attr(legacy, when) is "pageArea" or "contentArea" or "pageOdd" or "pageEven"
            ? new(Attr(legacy, when), Attr(legacy, when + "Target").Trim(), Attr(legacy, "startNew") == "1") : null;
    }

    void NextRegion()
    {
        if (currentRegion + 1 < (regions.ElementAtOrDefault(currentMaster)?.Length ?? 0))
            EnterRegion(currentRegion + 1);
        else NewPage();
    }

    void Advance(Transition action)
    {
        if (action.Kind is "pageOdd" or "pageEven")
        {
            bool even = action.Kind == "pageEven";
            if (cursor > 0 || currentRegion != 0 || action.StartNew) NewPage(blank:(pages.Count%2 != 0) != even);
            if ((pages.Count%2 == 0) != even) NewPage();
            return;
        }
        if (action.Target != "")
        {
            // XML IDs and unambiguous single-step SOM names. An unresolved
            // reference cannot be used to select an arbitrary master.
            if (targets.GetValueOrDefault(action.Target) is not { } target ||
                (target.Region < 0) != (action.Kind == "pageArea")) return;
            if (target.Master == currentMaster)
            {
                if (!action.StartNew && (target.Region < 0 || target.Region == currentRegion)) return;
                if (target.Region > currentRegion) { EnterRegion(target.Region); return; }
            }
            NewPage(target.Master, Math.Max(0, target.Region));
            return;
        }
        if (cursor == 0 && (action.Kind == "contentArea" || currentRegion == 0)) return;
        if (action.Kind == "contentArea") NextRegion();
        else NewPage();
    }

    // XFA 3.3 ch. 8. Keep successive unsplittable siblings together where
    // possible. Examine each chain once. A mandatory break takes precedence.
    static bool Adheres(Part a, Part b)
    {
        if (Break(a, "after") != null || Break(b, "before") != null) return false;
        return Attr(Child(a.Source, "keep"), "next") is "contentArea" or "pageArea" ||
            Attr(Child(b.Source, "keep"), "previous") is "contentArea" or "pageArea";
    }

    void Keep(List<Part> siblings, int index)
    {
        if (cursor <= 0 || breakPending != null || index > 0 && Adheres(siblings[index - 1], siblings[index])) return;
        int last = index;
        while (last + 1 < siblings.Count && Adheres(siblings[last], siblings[last + 1])) last++;
        if (last == index) return;
        double extent = siblings[last].Y + siblings[last].H - siblings[index].Y;
        if (extent <= Available + .001 && cursor + extent > Available + .001) Spill();
    }

    // Break vertical flows between items and horizontal flows between lines.
    // Keep a positioned subform or a table row together.
    void FlowPart(Part part, double x)
    {
        var src = part.Source;
        bool horizontal = FlowLayout(part.Instance) is "lr-tb" or "rl-tb";
        bool split = (src == template || horizontal || FlowLayout(part.Instance) is "tb" or "table") && part.Children.Count != 0
            && part.Instance.DisplayVisible && Attr(Child(src, "keep"), "intact") is not ("contentArea" or "pageArea");
        if (breakPending is { } pending) { breakPending = null; Advance(pending); }
        if (Break(part, "before") is { } required) Advance(required);
        if (!split && ContinueText(part,x))
        {
            if (Break(part,"after") is { } after) breakPending = after;
            return;
        }
        if (!split && cursor > 0 && cursor + part.H > Available + .001) Spill();
        if (split)
        {
            if (Child(src, "border") != null)
                pages[^1].Boxes.Add(new(src, null, left + x, top + cursor, part.W, Math.Min(part.H, height - cursor)));
            double bottom = 0;
            for (int i = 0; i < part.Children.Count;)
            {
                var child = part.Children[i];
                cursor += child.Y - bottom;
                bottom = child.Y + child.H;
                if (!horizontal)
                {
                    Keep(part.Children, i);
                    Flow(child, x + child.X);
                    i++;
                    continue;
                }
                int end = i + 1;
                while (end < part.Children.Count && part.Children[end].Y == child.Y)
                    bottom = Math.Max(bottom, child.Y + part.Children[end++].H);
                double lineHeight = bottom - child.Y;
                if (cursor > 0 && cursor + lineHeight > Available + .001) Spill();
                for (; i < end; i++)
                {
                    var item = part.Children[i];
                    Place(item, left + x + item.X, top + cursor);
                }
                cursor += lineHeight;
            }
            cursor += Math.Max(0, part.H - bottom);
        }
        else
        {
            Place(part, left + x, top + cursor);
            cursor += part.H;
        }
        if (finalPage == pages.Count && cursor > height+.001) overfilled = true;
        if (Break(part, "after") is { } next) breakPending = next;
    }

    public List<XfaSheet> Pages()
    {
        masters = template.Descendants().Where(e => e.Name.LocalName == "pageArea"
            && e.Parent?.Name.LocalName == "pageSet" && !Hidden(e)).ToArray();
        strategy = Attr(masters.FirstOrDefault()?.Parent,"relation");
        regions = masters.Select(m => m.Elements().Where(e => e.Name.LocalName == "contentArea" && !Hidden(e)).ToArray()).ToArray();
        void Register(XElement node, int master, int region)
        {
            string name = Attr(node, "name"), id = Attr(node, "id");
            if (name.Length > 0 && !name.StartsWith('#') && !targets.TryAdd(name, (master, region))) targets[name] = null;
            if (id.Length > 0 && !targets.TryAdd("#" + id, (master, region))) targets["#" + id] = null;
        }
        for (int i = 0; i < masters.Length; i++)
        {
            Register(masters[i], i, -1);
            for (int j = 0; j < regions[i].Length; j++) Register(regions[i][j], i, j);
        }
        NewPage();
        Flow(Measure(merge.Root,width), 0);
        return Finish();
    }
}
