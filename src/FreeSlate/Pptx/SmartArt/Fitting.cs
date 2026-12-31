using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Text;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// Fits the text of a laid-out SmartArt diagram (catalog: smartart.layout): a node whose text does not fit its box
/// (inside its geometry's text rectangle and its margins, without breaking words) applies its rules in order, its own
/// before those of its ancestors: a font size rule lowers the font size (whole points) to the rule's value, a size rule
/// lets the node grow in sixteenths of its height to the rule's limit (a factor of its size, or INF: as far as its
/// parent has room). Nodes of the same name then take the smallest font size, nodes made equal by an equ constraint
/// the largest height. The values found are pinned and the diagram laid out again (by the engine) until nothing
/// changes.
/// </summary>
static class Fitting
{

    /// <summary>One round of fitting; whether it pinned anything new.</summary>
    public static bool Fit(LayoutNode root, Func<XElement, double, LaidOutText> measure, Pins pins)
    {
        var nodes = root.Descendants().Prepend(root).Where(n => n.Text.Count > 0 && n.AlgorithmType == "tx").ToList();
        var changed = false;
        // Text of a size of its own is not fitted: the node takes that size, its margins follow it, and the boxes that
        // refer to its font size keep the size the constraints gave (see TextBody.ExplicitSize).
        foreach (var node in nodes.Where(n => !pins.TryGet(n, ExplicitFont, out _)))
        {
            if (TextBody.ExplicitSize(node) is { } size)
            {
                pins.Set(node, ExplicitFont, 1);
                pins.Set(node, BaseFont, Font(node));
                PinFont(node, size, pins);
                changed = true;
            }
        }
        nodes = nodes.Where(n => !pins.TryGet(n, ExplicitFont, out _)).ToList();
        foreach (var node in nodes)
        {
            var font = Font(node);
            changed |= FitNode(node, measure, pins);
            // A smaller font changes the text of the nodes that take their size from it: they are checked again in the
            // next round, laid out with it, before they grow.
            if (Font(node) < font - 1e-6)
                break;
        }
        foreach (var group in nodes.GroupBy(n => n.Name))
        {
            var least = group.MinBy(Font)!;
            foreach (var node in group)
            {
                if (Font(node) > Font(least) + 1e-6)
                {
                    if (Held(least, pins))
                        Hold(node, pins);
                    PinFont(node, Font(least), pins);
                    changed = true;
                }
            }
        }
        // Nodes an equ constraint on a font size makes equal (without a reference) take the smallest (measured:
        // CircleRelationship's circles, all nodes equ at 65, at the small circles' 40; target3's child texts).
        {
            foreach (var owner in root.Descendants().Prepend(root))
            {
                foreach (var constraint in owner.Constraints)
                {
                    var fontType = (string?)constraint.Attribute("type");
                    if (fontType is not ("primFontSz" or "secFontSz") || (string?)constraint.Attribute("op") != "equ"
                        || (string?)constraint.Attribute("refType") is { Length: > 0 } and not "none")
                        continue;
                    // Not those whose text has a size of its own (measured: Excel's block list, two texts at 38 beside one of 17).
                    var group = Constraints.Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType"))
                        .Where(n => n.Text.Count > 0 && n.AlgorithmType == "tx" && !pins.TryGet(n, ExplicitFont, out _)).ToList();
                    if (group.Count < 2)
                        continue;
                    if (fontType == "primFontSz")
                    {
                        var least = group.MinBy(Font)!;
                        var smallest = Font(least);
                        foreach (var node in group.Where(n => Font(n) > smallest + 1e-6))
                        {
                            if (Held(least, pins))
                                Hold(node, pins);
                            PinFont(node, smallest, pins);
                            changed = true;
                        }
                    }
                    else
                    {
                        var smallest = group.Min(SecondaryFont);
                        foreach (var node in group.Where(n => SecondaryFont(n) > smallest + 1e-6))
                        {
                            SetSecondary(node, smallest);
                            pins.Set(node, "secFontSz", smallest);
                            changed = true;
                        }
                    }
                }
            }
        }
        changed |= Tie(root, pins);
        changed |= Equalize(root, pins);
        return changed;
    }

    /// <summary>
    /// Nodes an equ constraint ties to another's font size share the size both ways: the one referred to takes the smaller
    /// size its follower needs (measured: titles of a row, each equal to the first one's, all at the longest's 50).
    /// </summary>
    static bool Tie(LayoutNode root, Pins pins)
    {
        var changed = false;
        // Until none moves any more: what the second follower takes from the one referred to concerns the first as well.
        for (var round = 0; round < 8 && TieOnce(root, pins); round++)
            changed = true;
        return changed;
    }

    static bool TieOnce(LayoutNode root, Pins pins)
    {
        var changed = false;
        foreach (var owner in root.Descendants().Prepend(root))
        {
            foreach (var constraint in owner.Constraints)
            {
                if ((string?)constraint.Attribute("type") != "primFontSz" || (string?)constraint.Attribute("op") != "equ" || (string?)constraint.Attribute("refType") != "primFontSz")
                    continue;
                var fact = double.TryParse((string?)constraint.Attribute("fact"), NumberStyles.Float, CultureInfo.InvariantCulture, out var f) && f > 0 ? f : 1;
                List<LayoutNode> Texts(string relation, string name, string point) =>
                    Constraints.Targets(owner, (string?)constraint.Attribute(relation), (string?)constraint.Attribute(name), (string?)constraint.Attribute(point))
                        .Where(n => n.Text.Count > 0 && n.AlgorithmType == "tx" && !pins.TryGet(n, ExplicitFont, out _)).ToList();
                var followers = Texts("for", "forName", "ptType");
                if (followers.Count == 0)
                    continue;
                var needed = followers.Min(Font);
                var size = Math.Round(needed / fact, MidpointRounding.AwayFromZero);
                var references = Texts("refFor", "refForName", "refPtType");
                // Not where the follower's size is what the other's gives, rounded (31 of 37 at 0.85).
                foreach (var reference in references.Where(n => Font(n) > size + 1e-6 && Math.Round(Font(n) * fact, MidpointRounding.AwayFromZero) > needed + 1e-6))
                {
                    PinFont(reference, size, pins);
                    changed = true;
                }
                // A follower that settled on a size of its own before comes down with the others.
                if (references.Count == 0)
                    continue;
                var shared = Math.Round(references.Min(Font) * fact, MidpointRounding.AwayFromZero);
                foreach (var follower in followers.Where(n => Font(n) > shared + 1e-6))
                {
                    PinFont(follower, shared, pins);
                    changed = true;
                }
            }
        }
        return changed;
    }

    public static double Font(LayoutNode node) => TextBody.PrimaryFont(node);

    /// <summary>
    /// A node's secondary font size: its secFontSz, else 78 % of the primary, rounded to whole points as Office writes
    /// every size of a diagram (measured: PowerPoint's drawings 36 → 28, 46 → 36, 65 → 51, none of 3884 sizes in the
    /// decks fractional; Word's 15 → 12, 13 → 10).
    /// </summary>
    public static double SecondaryFont(LayoutNode node) =>
        Math.Round(node.Values.TryGetValue("secFontSz", out var s) && double.IsFinite(s) ? s : Font(node) * 0.78, MidpointRounding.AwayFromZero);

    /// <summary>Sets a node's font size for a trial: margins given in font sizes follow it.</summary>
    static void SetFont(LayoutNode node, double size)
    {
        var old = Font(node);
        node.Values["primFontSz"] = size;
        foreach (var side in new[] { "lMarg", "rMarg", "tMarg", "bMarg" })
        {
            if (MarginFromFont(node, side) is { } factor)
                node.Values[side] = factor * size;
        }
        if (node.Values.TryGetValue("secFontSz", out var secondary) && old > 0)
            node.Values["secFontSz"] = secondary * size / old;
    }

    /// <summary>Sets a node's secondary font size for a trial: margins given in secondary sizes follow it.</summary>
    static void SetSecondary(LayoutNode node, double size)
    {
        node.Values["secFontSz"] = size;
        foreach (var side in new[] { "lMarg", "rMarg", "tMarg", "bMarg" })
        {
            if (MarginFromFont(node, side, "secFontSz") is { } factor)
                node.Values[side] = factor * size;
        }
    }

    /// <summary>
    /// The pins of a node whose text has a size of its own (see <see cref="TextBody.ExplicitSize"/>): that it has, and
    /// the font size the constraints gave it, which the boxes referring to its font size keep (see
    /// <see cref="Constraints"/>).
    /// </summary>
    public const string ExplicitFont = "primFontSz.explicit", BaseFont = "primFontSz.base";

    /// <summary>
    /// Keeps the sizes that refer to a node's font size as they are while its text takes a smaller one: that of a shape
    /// somebody scaled by hand is fitted to it only once the layout stands, and so are those equal to it (measured: vList2's
    /// titles as high as 49 points make them, their texts at the 45 that one made smaller holds).
    /// </summary>
    static void Hold(LayoutNode node, Pins pins)
    {
        if (!pins.TryGet(node, BaseFont, out _))
            pins.Set(node, BaseFont, Font(node));
    }

    static bool Held(LayoutNode node, Pins pins) => pins.TryGet(node, BaseFont, out _) && !pins.TryGet(node, ExplicitFont, out _);

    static void PinFont(LayoutNode node, double size, Pins pins)
    {
        var old = Font(node);
        SetFont(node, size);
        pins.Set(node, "primFontSz", size);
        if (node.Values.TryGetValue("secFontSz", out var secondary) && old > 0)
            pins.Set(node, "secFontSz", secondary);
    }

    /// <summary>The factor of a margin constraint on the primary font size, if the node's margin is one.</summary>
    static double? MarginFromFont(LayoutNode node, string side, string font = "primFontSz")
    {
        foreach (var constraint in node.Constraints)
        {
            if ((string?)constraint.Attribute("type") == side && (string?)constraint.Attribute("refType") == font
                && (string?)constraint.Attribute("for") is null or "self")
                return double.TryParse((string?)constraint.Attribute("fact"), NumberStyles.Float, CultureInfo.InvariantCulture, out var f) ? f : 1;
        }
        return null;
    }

    /// <summary>Whether the node's text fits its box at its current font size, the height it needs (points), and whether any word overflows horizontally.</summary>
    internal static (bool Fits, double Needed, bool Overflow) Check(LayoutNode node, Func<XElement, double, LaidOutText> measure)
    {
        var primary = Font(node);
        var body = TextBody.Build(node, primary, SecondaryFont(node));
        var (l, r) = (TextBody.Margin(node, "lMarg", primary), TextBody.Margin(node, "rMarg", primary));
        var (t, b) = (TextBody.Margin(node, "tMarg", primary), TextBody.Margin(node, "bMarg", primary));
        // The text lies in the geometry's text rectangle (a rounded rectangle's inside its corners), within the margins.
        // A text node without a box of its own fits its text in the shape showing it (measured: pyramid1's levels; a
        // text node with a box fits in it, process3's titles in theirs below their shapes).
        var (areaWidth, areaHeight) = Output.TextArea(node.W * node.H <= 1e-9 && Output.ShownBy(node) is { } shown ? shown : node);
        // Text that somebody made run up or down has the shape's height for its lines and the width for their number.
        if (TextBody.Turned(node))
            ((areaWidth, areaHeight), (l, r), (t, b)) = ((areaHeight, areaWidth), (t, b), (l, r));
        var width = areaWidth * Engine.PtPerMm - l - r;
        if (width <= 0)
            return (false, double.PositiveInfinity, true);
        var layout = measure(body, width);
        var overflow = layout.Lines.Any(line => line.Width > width + 0.01) || BrokenWord(layout);
        var needed = TextHeight(layout, body) + t + b;
        node.Note = string.Create(CultureInfo.InvariantCulture, $"font {primary:0.#} text {needed - t - b:0.##} lines {layout.Lines.Count} margins {t:0.#}/{b:0.#} width {width:0.#} area {areaHeight * Engine.PtPerMm:0.#}{(overflow ? " overflow" : "")}");
        return (!overflow && needed <= areaHeight * Engine.PtPerMm + 0.01, needed, overflow);
    }

    /// <summary>
    /// The height SmartArt gives the text (points): every line as high as its font's lines are (the line's highest run)
    /// times its paragraph's line spacing (lnSpc, 90 % in most layouts), and between paragraphs the previous one's space
    /// after (spcAft, a share of its font's height); the text lies within the geometry's text rectangle and the margins
    /// (measured: vList2 grown for 1 to 4 paragraphs at 42 to 65 pt, the font sizes process3 and hProcess3 keep). Below its
    /// baseline the last line takes what it does at single spacing, a quarter of its height at most, while closer lines
    /// leave no more than that quarter of theirs (measured in 28 fonts with one and two lines at 100, 90, 80 and 70 %,
    /// within 0.0005 em: at 90 % 0.007 em more in Aptos, 0.025 of the line in Courier New, nothing in Calibri and Arial).
    /// </summary>
    static double TextHeight(LaidOutText layout, XElement body)
    {
        var paragraphs = body.Elements(A + "p").ToList();
        static (double Height, double Below) Font(LaidOutLine line) => line.Runs
            .Select(r => Docx.Layout.WordFonts.LineMetrics(r.Style.Font.Data, r.Style.Size)).Select(m => (m.Above + m.Below, m.Below)).DefaultIfEmpty().Max();
        double total = 0;
        var previous = -1;
        for (var i = 0; i < layout.Lines.Count; i++)
        {
            var line = layout.Lines[i];
            var paragraph = line.Paragraph >= 0 && line.Paragraph < paragraphs.Count ? paragraphs[line.Paragraph] : null;
            var spacing = paragraph?.Element(A + "pPr")?.Element(A + "lnSpc");
            if (spacing?.Element(A + "spcPts")?.Attribute("val") is { } points)
                total += (long)points / 100.0;
            else
            {
                var ((height, below), share) = (Font(line), (spacing?.Element(A + "spcPct")?.Attribute("val") is { } given ? (long)given : 100000) / 100000.0);
                total += height * share;
                if (i == layout.Lines.Count - 1)
                    total += Math.Max(0, Math.Min(below, height / 4) - height * share / 4);
            }
            if (i > 0 && line.Paragraph != previous && previous >= 0 && previous < paragraphs.Count)
                total += SpaceAfter(paragraphs[previous]) * Font(layout.Lines[i - 1]).Height;
            previous = line.Paragraph;
        }
        return total;
    }

    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    static double SpaceAfter(XElement paragraph) =>
        (paragraph.Element(A + "pPr")?.Element(A + "spcAft")?.Element(A + "spcPct")?.Attribute("val") is { } v ? (long)v : 0) / 100000.0;


    /// <summary>A word broken across lines: a line ending without a space continued by one in the same paragraph.</summary>
    static bool BrokenWord(LaidOutText layout)
    {
        for (var i = 0; i + 1 < layout.Lines.Count; i++)
        {
            var (line, next) = (layout.Lines[i], layout.Lines[i + 1]);
            if (line.Paragraph != next.Paragraph || line.Runs.Count == 0 || next.Runs.Count == 0 || line.Break >= 0)
                continue;
            var end = line.Runs[^1].Text;
            var start = next.Runs[0].Text;
            if (end.Length > 0 && start.Length > 0 && !char.IsWhiteSpace(end[^1]) && end[^1] != '-' && !char.IsWhiteSpace(start[0]))
                return true;
        }
        return false;
    }

    /// <summary>The rules applying to a node: its own, then those of its ancestors that target it.</summary>
    static List<XElement> Rules(LayoutNode node)
    {
        var result = node.Rules.Where(r => (string?)r.Attribute("for") is null or "self").ToList();
        for (var ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
        {
            foreach (var rule in ancestor.Rules)
            {
                if (Constraints.Targets(ancestor, (string?)rule.Attribute("for"), (string?)rule.Attribute("forName"), (string?)rule.Attribute("ptType")).Contains(node))
                    result.Add(rule);
            }
        }
        return result;
    }

    static double? Number(XElement rule, string attribute)
    {
        var text = (string?)rule.Attribute(attribute);
        if (text == "INF")
            return double.PositiveInfinity;
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && !double.IsNaN(v) ? v : null;
    }

    /// <summary>The room a placed subtree takes (its drawing nodes' boxes).</summary>
    static (double X, double Y, double W, double H) Taken(LayoutNode node)
    {
        double minY = double.MaxValue, maxY = double.MinValue, minX = double.MaxValue, maxX = double.MinValue;
        foreach (var n in node.Descendants().Prepend(node))
        {
            if ((string?)n.Shape?.Attribute("type") is null or "none")
                continue;
            minX = Math.Min(minX, n.X);
            minY = Math.Min(minY, n.Y);
            maxX = Math.Max(maxX, n.X + n.W);
            maxY = Math.Max(maxY, n.Y + n.H);
        }
        return minY == double.MaxValue ? (node.X, node.Y, node.W, node.H) : (minX, minY, maxX - minX, maxY - minY);
    }

    /// <summary>
    /// How high a node may grow without its diagram having to shrink (mm): by the room left in the nearest lin or snake
    /// ancestor along a vertical line (or across a horizontal one), else in the diagram.
    /// </summary>
    static double Room(LayoutNode node)
    {
        var child = node;
        for (var ancestor = node.Parent; ancestor != null; child = ancestor, ancestor = ancestor.Parent)
        {
            if (ancestor.AlgorithmType is not ("lin" or "snake"))
                continue;
            var vertical = ancestor.AlgorithmType == "lin" && (ancestor.Param("linDir") ?? "fromL") is "fromT" or "fromB";
            if (vertical)
            {
                var used = ancestor.Children.Where(c => c.AlgorithmType != "conn").Sum(c => Taken(c).H);
                return node.H + Math.Max(0, ancestor.H - used);
            }
            return node.H + Math.Max(0, ancestor.H - Taken(child).H);
        }
        var root = node;
        while (root.Parent != null)
            root = root.Parent;
        return node.H + Math.Max(0, root.H - Taken(root).H);
    }

    static bool FitNode(LayoutNode node, Func<XElement, double, LaidOutText> measure, Pins pins)
    {
        if (Check(node, measure).Fits)
            return false;
        var changed = false;
        var startFont = Font(node);
        if (!pins.StartHeight.TryGetValue(node, out var startHeight))
            pins.StartHeight[node] = startHeight = node.H;
        foreach (var rule in Rules(node))
        {
            var type = (string?)rule.Attribute("type");
            // A rule on the secondary size lowers it alone (measured: target3's child texts at 46 pt beside their
            // parents' 65, the primary sizes equal by their constraint).
            if (type is "secFontSz")
            {
                var limit = Number(rule, "val") ?? (Number(rule, "fact") is { } f ? f * SecondaryFont(node) : 5);
                var (low, high) = ((int)Math.Ceiling(limit), (int)Math.Floor(SecondaryFont(node) + 1e-9));
                if (high < low)
                    continue;
                SetSecondary(node, low);
                if (!Check(node, measure).Fits)
                {
                    pins.Set(node, "secFontSz", low);
                    changed = true;
                    continue;
                }
                while (low < high)
                {
                    var middle = (low + high + 1) / 2;
                    SetSecondary(node, middle);
                    if (Check(node, measure).Fits)
                        low = middle;
                    else
                        high = middle - 1;
                }
                SetSecondary(node, low);
                pins.Set(node, "secFontSz", low);
                return true;
            }
            if (type is "primFontSz" or "secFontSz")
            {
                var limit = Number(rule, "val") ?? (Number(rule, "fact") is { } f ? f * startFont : 5);
                // The largest whole size down to the limit that fits (binary search: smaller sizes fit as well).
                var (low, high) = ((int)Math.Ceiling(limit), (int)Math.Floor(Font(node)));
                if (high < low)
                    continue;
                if (node.FactorX != 1 || node.FactorY != 1)
                    Hold(node, pins);
                SetFont(node, low);
                if (!Check(node, measure).Fits)
                {
                    PinFont(node, low, pins);
                    changed = true;
                    continue;
                }
                while (low < high)
                {
                    var middle = (low + high + 1) / 2;
                    SetFont(node, middle);
                    if (Check(node, measure).Fits)
                        low = middle;
                    else
                        high = middle - 1;
                }
                PinFont(node, low, pins);
                return true;
            }
            if (type is "w")
            {
                // The node grows in 32nds of the way to the rule's limit (val, or fact times what its width constraint
                // refers to) and takes the first width that fits (measured: AccentedPicture's descriptions, w = 0.1 userW
                // with a rule to 1 userW, at 13/32 of the way).
                if (!pins.StartWidth.TryGetValue(node, out var startWidth))
                    pins.StartWidth[node] = startWidth = node.W;
                var limit = Number(rule, "val") is { } v && double.IsFinite(v) ? v
                    : Number(rule, "fact") is { } f ? f * (Constraints.Reference(node, "w") is { } reference ? reference * node.Scale : startWidth) : startWidth;
                if (!double.IsFinite(limit) || limit <= node.W + 1e-6)
                    continue;
                for (var step = 1; step <= 32; step++)
                {
                    var width = startWidth + (limit - startWidth) * step / 32;
                    if (width <= node.W + 1e-9)
                        continue;
                    node.W = width;
                    if (step < 32 && !Check(node, measure).Fits)
                        continue;
                    pins.Set(node, "w", width / Math.Max(node.Scale, 1e-9));
                    node.Values["w"] = width;
                    changed = true;
                    break;
                }
                if (Check(node, measure).Fits)
                    return true;
                continue;
            }
            if (type is "h")
            {
                // One scaled by hand grows as it would without that and lowers its font size for the rest (measured: one of
                // vList2's three titles made smaller, all as high as 49 points make them, their texts at the 45 it holds).
                if (node.FactorX != 1 || node.FactorY != 1)
                    continue;
                // Growing height cannot resolve a word wider than the shape (measured: Word's process1 keeps h=49.5 pt
                // and lowers font size to 16 pt instead of bloating h when a word overflows horizontally at 18 pt).
                var (_, needed, overflow) = Check(node, measure);
                if (overflow)
                    continue;
                // The node grows until the text fits, in the steps of Growth (measured: 21/16, 39/16 …), as far as the rule
                // and its parent's room allow.
                var limit = Number(rule, "val") is { } v ? v : Number(rule, "fact") is { } f ? f * startHeight : startHeight;
                limit = Math.Min(limit, Room(node));
                if (Constraints.UpperBound(node, "h") is { } upper)
                    limit = Math.Min(limit, Math.Max(upper * node.Scale, node.H));
                // The text needs that much of the geometry's text rectangle: the height giving it (a rounded rectangle's
                // text rectangle is smaller by its corners).
                var wanted = HeightFor(node, needed / Engine.PtPerMm);
                if (startHeight > 0)
                    wanted = Math.Max(wanted, Growth(wanted / startHeight) * startHeight);
                var height = wanted;
                if (wanted > limit + 1e-6)
                    height = startHeight > 0 ? Math.Floor(limit / startHeight * 16 + 1e-9) / 16 * startHeight : limit;
                if (height > node.H + 1e-6)
                {
                    var prevH = node.H;
                    node.H = height;
                    var (fitsAfter, _, overflowAfter) = Check(node, measure);
                    if (overflowAfter)
                    {
                        // Growing height narrowed a rounded/tapered text rectangle and caused word overflow; revert and try the next rule.
                        node.H = prevH;
                        continue;
                    }
                    pins.Set(node, "h", height / Math.Max(node.Scale, 1e-9));
                    node.Values["h"] = height;
                    changed = true;
                    if (wanted <= limit + 1e-6 && fitsAfter)
                        return true;
                }
                else if (wanted <= limit + 1e-6 && Check(node, measure).Fits)
                    return true;
            }
        }
        return changed;
    }

    /// <summary>
    /// Gives the texts on a line that may grow without bound (their own first rule, h to INF) the height their words need
    /// at the font size and width they have now, where a rule of the line lowers their font size as long as its children do
    /// not fit it: size and height are found together, the largest size at which the line holds its grown texts (measured:
    /// vList2 with one to eight subpoints under each of its three titles, 53, 41, 29 and 18 points).
    /// </summary>
    public static void Grow(LayoutNode line, Pins pins)
    {
        if (pins.Measure is not { } measure || !line.Rules.Any(r => (string?)r.Attribute("type") == "primFontSz"))
            return;
        static bool Unbounded(LayoutNode node) =>
            node.Rules.FirstOrDefault(r => (string?)r.Attribute("for") is null or "" or "self") is { } first
            && (string?)first.Attribute("type") == "h" && (string?)first.Attribute("val") == "INF";
        bool Mine(LayoutNode node)
        {
            var ancestor = node.Parent;
            while (ancestor != null && ancestor.AlgorithmType is not ("lin" or "snake"))
                ancestor = ancestor.Parent;
            return ancestor == line;
        }
        var texts = line.Descendants().Where(n => n.AlgorithmType == "tx" && n.Text.Count > 0 && Unbounded(n) && Mine(n) && !Held(n, pins)).ToList();
        if (texts.Count == 0)
            return;
        void Evaluate()
        {
            Constraints.EvaluateList(line, pins);
            // Twice: what stands below a text whose own bound lowers its height moves up with it.
            for (var pass = 0; pass < 2; pass++)
            {
                foreach (var child in line.Children)
                {
                    Constraints.EvaluateOwn(child, pins);
                    Engine.Refresh(child, pins);
                }
            }
        }
        foreach (var text in texts)
            pins.Remove(text, "h");
        Evaluate();
        var heights = new Dictionary<LayoutNode, double>();
        foreach (var text in texts)
        {
            if (!(text.Values.TryGetValue("w", out var width) && double.IsFinite(width) && width > 0 && text.Values.TryGetValue("h", out var height) && double.IsFinite(height) && height > 0))
                continue;
            height /= Changed(text, "h");
            (text.W, text.H) = (width / Changed(text, "w"), height);
            var (fits, needed, _) = Check(text, measure);
            if (!fits && double.IsFinite(needed))
                height *= Growth(HeightFor(text, needed / Engine.PtPerMm) / height);
            heights[text] = Constraints.UpperBound(text, "h") is { } upper ? Math.Min(height, Math.Max(upper / Changed(text, "h"), text.H)) : height;
        }
        // Heights an equ constraint makes equal are all the largest one's.
        for (var owner = line; owner != null; owner = owner.Parent)
        {
            foreach (var constraint in owner.Constraints)
            {
                if ((string?)constraint.Attribute("type") != "h" || (string?)constraint.Attribute("op") != "equ" || constraint.Attribute("val") != null || (string?)constraint.Attribute("refType") is { Length: > 0 } and not "none")
                    continue;
                var group = Constraints.Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Where(heights.ContainsKey).ToList();
                foreach (var text in group)
                    heights[text] = group.Max(n => heights[n]);
            }
        }
        // Only a height that grew is held: what refers to another's height goes by the one its constraints give (measured:
        // process3's title shapes, 1.2 of the font size, beside titles their own bound keeps lower).
        var grown = heights.Select(e => KeyValuePair.Create(e.Key, e.Value * Changed(e.Key, "h"))).Where(e => e.Value > e.Key.Values["h"] + 1e-6).ToList();
        foreach (var (text, height) in grown)
            pins.Set(text, "h", height);
        if (grown.Count > 0)
            Evaluate();
    }

    /// <summary>
    /// The share of its height a box grows to where its words need <paramref name="needed"/> of it: doubled until they fit,
    /// then the last step halved five times (measured: 33/32, 38/32 and 55/32 below twice the height, 35/16 and 49/16 below
    /// four times, 33/8 and 61/8 below eight times).
    /// </summary>
    static double Growth(double needed)
    {
        if (needed <= 1)
            return 1;
        var step = Math.Pow(2, Math.Floor(Math.Log2(needed))) / 32;
        return Math.Ceiling(needed / step - 1e-9) * step;
    }

    /// <summary>The node height whose geometry's text rectangle is <paramref name="area"/> high (mm).</summary>
    internal static double HeightFor(LayoutNode node, double area)
    {
        var height = node.H;
        var saved = node.H;
        for (var round = 0; round < 4; round++)
        {
            node.H = height;
            var have = Output.TextArea(node).H;
            if (Math.Abs(have - area) < 1e-6 || height <= 0)
                break;
            height *= area / Math.Max(have, 1e-9);
        }
        node.H = saved;
        return height;
    }

    /// <summary>The factor somebody changed a node's width or height by; 1 for one made nothing.</summary>
    static double Changed(LayoutNode node, string type) => node.Factor(type) is > 0 and var factor ? factor : 1;

    /// <summary>Makes sizes equal (the largest) where an equ constraint without a value, or one by a font size, asks for it.</summary>
    static bool Equalize(LayoutNode root, Pins pins)
    {
        var changed = false;
        foreach (var node in root.Descendants().Prepend(root))
        {
            foreach (var constraint in node.Constraints)
            {
                if ((string?)constraint.Attribute("op") != "equ" || constraint.Attribute("val") != null || (string?)constraint.Attribute("refType") is { Length: > 0 } and not ("none" or "primFontSz"))
                    continue;
                var type = (string?)constraint.Attribute("type");
                if (type is not ("h" or "w"))
                    continue;
                var targets = Constraints.Targets(node, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType"));
                // Only the shapes are made equal, not the nodes that arrange them (measured: hierarchy4's boxes, equal
                // by ptType node, while their columns stay as high as they are).
                var parts = targets.Where(t => t.Children.Count == 0).ToList();
                // Those somebody made larger or smaller are so beside the others.
                double Size(LayoutNode n) => (type == "h" ? n.H : n.W) / Changed(n, type);
                // Equal by their constraints, but one stands on a line that had to shrink: the others shrink with it
                // (measured: columns of boxes with six, two and no boxes below their heads, all as high as the longest
                // column leaves them).
                if (parts.Count > 1 && Size(parts[0]) / Math.Max(parts[0].Scale, 1e-9) is var full && parts.All(t => Math.Abs(Size(t) / Math.Max(t.Scale, 1e-9) - full) < 1e-6)
                    && parts.MinBy(t => Math.Abs(Size(t))) is { } least && Size(least) is not 0 and var shrunk && parts.Any(t => Math.Abs(Size(t) - shrunk) > 1e-6))
                {
                    foreach (var target in parts)
                        pins.Set(target, type, shrunk * Changed(target, type));
                    changed = true;
                    continue;
                }
                targets = parts.Where(t => t.AlgorithmType == "tx" || (string?)t.Shape?.Attribute("type") is { } shape && shape != "none").ToList();
                if (targets.Count < 2)
                    continue;
                var largest = targets.Max(Size);
                foreach (var target in targets)
                {
                    if (Size(target) < largest - 1e-6)
                    {
                        pins.Set(target, type, largest * Changed(target, type) / Math.Max(target.Scale, 1e-9));
                        changed = true;
                    }
                }
            }
        }
        return changed;
    }
}
