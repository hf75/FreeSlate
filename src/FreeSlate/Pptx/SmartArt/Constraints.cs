using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Text;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>
/// Values the text fitting fixes for the next layout (font sizes, grown or equalized heights), which the constraints
/// then no longer set; lengths in the units of the constraints (before the parent's algorithm scales the node).
/// </summary>
public sealed class Pins
{
    readonly Dictionary<(LayoutNode Node, string Type), double> values = [];

    /// <summary>Lays a text body out in a width (points); null where the diagram is laid out without its texts.</summary>
    public Func<XElement, double, LaidOutText>? Measure { get; init; }

    /// <summary>The height a node had when its text was first fitted (points), the unit of its growth steps.</summary>
    public Dictionary<LayoutNode, double> StartHeight { get; } = [];

    /// <summary>The width a node had when its text was first fitted (mm), where a rule lets it grow.</summary>
    public Dictionary<LayoutNode, double> StartWidth { get; } = [];

    public bool TryGet(LayoutNode node, string type, out double value) => values.TryGetValue((node, type), out value);

    public void Set(LayoutNode node, string type, double value) => values[(node, type)] = value;

    public void Remove(LayoutNode node, string type) => values.Remove((node, type));

    public IEnumerable<(string Type, double Value)> Of(LayoutNode node) =>
        values.Where(v => v.Key.Node == node).Select(v => (v.Key.Type, v.Value));
}

/// <summary>
/// Evaluates the constraints of a layout tree (dgm:constr, catalog: smartart.layout): every node's list in document
/// order, the nodes in tree order, each constraint setting a value of its targets (the declaring node, its children or
/// its descendants of a name or point type) to an absolute value or to a value of a reference node times a factor;
/// gte and lte only raise or lower a value already set (a list's bounds on others in its order, a node's bounds on
/// itself at the end), equ without a value makes the targets' values equal, and a constraint without a value or
/// reference gives 0 where nothing else sets the value. When a node has its box, its list
/// is evaluated again: its children's values follow its actual size (the composite's ar works that way, ECMA-376
/// §21.4.7.49). Sizes and positions are in millimeters, font sizes in points.
/// </summary>
public static class Constraints
{
    /// <summary>The value types that make up a node's own box, which its parent's algorithm gives it.</summary>
    static readonly HashSet<string> Box = ["w", "h", "l", "t", "r", "b", "ctrX", "ctrY"];

    static double? Number(XElement element, string attribute)
    {
        var text = (string?)element.Attribute(attribute);
        if (text == null)
            return null;
        if (text == "INF")
            return double.PositiveInfinity;
        if (text == "NaN")
            return double.NaN;
        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    /// <summary>The nodes a constraint or rule applies to, seen from the node declaring it.</summary>
    public static List<LayoutNode> Targets(LayoutNode owner, string? relation, string? name, string? ptType)
    {
        IEnumerable<LayoutNode> candidates = relation switch
        {
            "ch" => owner.Children,
            "des" => owner.Descendants(),
            _ => [owner],
        };
        if (!string.IsNullOrEmpty(name))
            candidates = candidates.Where(n => n.Name == name);
        if (!string.IsNullOrEmpty(ptType) && ptType != "all")
            // A node that shows points counts by them, not by the point it stands at (measured: PlusandMinus' two texts,
            // nodes of the diagram's own point showing its nodes, at the 65 its root gives its descendant nodes; an
            // organization chart's field at a node showing the transition behind it, at the size given to transitions and
            // not as large as the names).
            candidates = candidates.Where(n => n.Text.Count > 0 ? n.Text.Any(p => DataModel.Matches(p, ptType)) : DataModel.Matches(n.Point, ptType));
        return candidates.ToList();
    }

    /// <summary>
    /// Evaluates all constraints of the tree under <paramref name="root"/>, again until no value changes: a constraint
    /// may refer to a value a later one sets (h from primFontSz before primFontSz is given).
    /// </summary>
    public static void Evaluate(LayoutNode root, Pins? pins = null)
    {
        var nodes = root.Descendants().Prepend(root).ToList();
        foreach (var node in nodes)
        {
            node.FromAncestors.Clear();
            node.Bounded = default;
            for (var ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
            {
                // Only constraints that give a value (not those that make values equal or give 0 where none is set).
                foreach (var constraint in ancestor.Constraints.Where(c => !Own(c) && !Bound(c)
                             && (c.Attribute("val") != null || (string?)c.Attribute("refType") is { Length: > 0 } and not "none")))
                {
                    if (Targets(ancestor, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(node))
                        node.FromAncestors.Add((string?)constraint.Attribute("type") ?? "");
                }
            }
        }
        if (pins != null)
        {
            foreach (var node in nodes)
            {
                foreach (var (type, value) in pins.Of(node))
                    node.Values[type] = value;
            }
        }
        for (var pass = 0; pass < 8; pass++)
        {
            var before = nodes.Select(n => n.Values.Count + n.Values.Values.Sum(v => double.IsFinite(v) ? v : 0)).ToList();
            // A node's own values first, those its ancestors set for it over them (the nearest last), bounds at the end.
            foreach (var node in nodes)
            {
                foreach (var constraint in node.Constraints.Where(c => Own(c) && !Bound(c)))
                {
                    // A value an ancestor sets is the ancestor's: the node's own would only stand in for it meanwhile
                    // (bList2's composite, w = 1 of its own, takes its height from the width its parent gives).
                    if (!node.FromAncestors.Contains((string?)constraint.Attribute("type") ?? ""))
                        Apply(node, constraint, pins, null);
                }
            }
            // A list's bounds on others hold in its order (measured: NumberedDotsVertical's titles placed from their
            // circles as their bound leaves them); a node's bounds on itself at the end.
            foreach (var node in nodes)
            {
                foreach (var constraint in node.Constraints.Where(c => !Own(c)))
                    Apply(node, constraint, pins, null);
            }
            foreach (var node in nodes)
            {
                foreach (var constraint in node.Constraints.Where(c => Bound(c) && Own(c)))
                    Apply(node, constraint, pins, null);
            }
            var after = nodes.Select(n => n.Values.Count + n.Values.Values.Sum(v => double.IsFinite(v) ? v : 0)).ToList();
            if (before.SequenceEqual(after))
                break;
        }
    }

    static bool Own(XElement constraint) => (string?)constraint.Attribute("for") is null or "" or "self";

    static bool Bound(XElement constraint) => (string?)constraint.Attribute("op") is "lte" or "gte";

    /// <summary>
    /// Evaluates a node's list again once it has its box: the values of its children and descendants follow its size,
    /// its own box stays as given, and its own values give way to those its ancestors set.
    /// </summary>
    public static void EvaluateList(LayoutNode node, Pins? pins)
    {
        FindBounded(node, pins);
        for (var pass = 0; pass < 2; pass++)
        {
            foreach (var constraint in node.Constraints.Where(c => !Bound(c) || !Own(c)))
            {
                var type = (string?)constraint.Attribute("type") ?? "";
                if (Own(constraint) && node.FromAncestors.Contains(type))
                    continue;
                Apply(node, constraint, pins, node);
            }
            foreach (var constraint in node.Constraints.Where(c => Bound(c) && Own(c)))
                Apply(node, constraint, pins, node);
            ApplyAncestorFontBounds(node, pins);
        }
        // The list's bounds on other nodes once more, until they hold together (measured: hList2's pictures, w and h each
        // at most the other and a third of their composite's, square at a third of its width).
        var bounds = node.Constraints.Where(c => Bound(c) && !Own(c)).ToList();
        for (var pass = 0; pass < 4 && bounds.Count > 0; pass++)
        {
            var before = Snapshot(node);
            foreach (var constraint in bounds)
                Apply(node, constraint, pins, node);
            if (Snapshot(node).SequenceEqual(before))
                break;
        }
    }

    /// <summary>
    /// Whether a bound of a composite's list on the sizes of its children holds for one of them only: a lower bound, and an
    /// upper one of a height by a width or of a width by a height. The first child that such a bound changes has all of its
    /// bounds, the others none (measured: three children in every order of the list; at most 0.1 of the composite's height
    /// for a height holds for all of them, 0.2 of its width for the first).
    /// </summary>
    static bool Single(LayoutNode owner, XElement constraint) =>
        owner.AlgorithmType == "composite" && Bound(constraint) && (string?)constraint.Attribute("for") == "ch"
        && (string?)constraint.Attribute("refFor") is null or "" or "self"
        && ((string?)constraint.Attribute("type"), (string?)constraint.Attribute("refType"), (string?)constraint.Attribute("op")) is
            ("w" or "h", "w" or "h", "gte") or ("w", "h", "lte") or ("h", "w", "lte");

    /// <summary>Finds the child of a composite that has the bounds for one child only (see Single), by the sizes the rest of the list gives.</summary>
    static void FindBounded(LayoutNode node, Pins? pins)
    {
        var single = node.Constraints.Where(c => Single(node, c)).ToList();
        if (single.Count == 0)
            return;
        foreach (var constraint in node.Constraints.Where(c => !Own(c) && !Bound(c)))
            Apply(node, constraint, pins, node);
        node.Bounded = (true, node.Children.FirstOrDefault(child => single.Any(c =>
            Targets(node, "ch", (string?)c.Attribute("forName"), (string?)c.Attribute("ptType")).Contains(child)
            && Get(child, (string?)c.Attribute("type") ?? "") is { } value && Get(node, (string?)c.Attribute("refType") ?? "") is { } reference
            && (Number(c, "fact") ?? 1) * reference is var bound && ((string?)c.Attribute("op") == "gte" ? value < bound - 1e-9 : value > bound + 1e-9))));
    }

    /// <summary>
    /// Applies the ancestors' constraints that give a node's descendants a value by the node's own size once more, now
    /// that it has its box: they mean the size it is laid out with, not the one its line had to shrink (measured with
    /// columns of boxes 0.28 of the column's width high, set by the diagram's list, three columns sharing its width).
    /// </summary>
    public static void EvaluateFollowers(LayoutNode node, Pins? pins)
    {
        if (node.Children.Count == 0)
            return;
        for (var ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
        {
            foreach (var constraint in ancestor.Constraints)
            {
                if ((string?)constraint.Attribute("refForName") == node.Name && (string?)constraint.Attribute("for") == "des"
                    && (string?)constraint.Attribute("refType") is "w" or "h" && !Bound(constraint))
                    Apply(ancestor, constraint, pins, ancestor, node);
            }
        }
    }

    /// <summary>The values of a node's subtree, in order, to tell whether evaluating changed any.</summary>
    static List<double> Snapshot(LayoutNode node) =>
        node.Descendants().Prepend(node).SelectMany(n => n.Values.OrderBy(v => v.Key, StringComparer.Ordinal).Select(v => v.Value)).ToList();

    /// <summary>
    /// Applies a node's constraints on itself again once its parent's list has given it new values: those its ancestors
    /// do not set (h = 0.6 w follows a new width), then its bounds (h ≤ 0.4 w caps a height its parent's width gives;
    /// measured with process3).
    /// </summary>
    public static void EvaluateOwn(LayoutNode node, Pins? pins)
    {
        foreach (var constraint in node.Constraints.Where(c => Own(c) && !Bound(c)))
        {
            var type = (string?)constraint.Attribute("type") ?? "";
            if (!node.FromAncestors.Contains(type))
                Apply(node, constraint, pins, null);
        }
        foreach (var constraint in node.Constraints.Where(c => Own(c) && Bound(c)))
            Apply(node, constraint, pins, null);
        ApplyAncestorFontBounds(node, pins);
    }

    /// <summary>
    /// Applies a node's constraints on itself that are not its box again once it has its box (measured: venn3's
    /// margins, 0.156 of the circle's width as placed).
    /// </summary>
    public static void EvaluateOwnValues(LayoutNode node, Pins? pins)
    {
        foreach (var constraint in node.Constraints.Where(c => Own(c) && !Bound(c) && !Box.Contains((string?)c.Attribute("type") ?? "")))
        {
            if (!node.FromAncestors.Contains((string?)constraint.Attribute("type") ?? ""))
                Apply(node, constraint, pins, null);
        }
    }

    /// <summary>Re-enforces ancestor font-size bounds (lte/gte) targeting <paramref name="node"/> after its own constraints run.</summary>
    static void ApplyAncestorFontBounds(LayoutNode node, Pins? pins)
    {
        for (var ancestor = node.Parent; ancestor != null; ancestor = ancestor.Parent)
        {
            foreach (var constraint in ancestor.Constraints)
            {
                if (!Bound(constraint) || Own(constraint))
                    continue;
                if ((string?)constraint.Attribute("type") is not ("primFontSz" or "secFontSz"))
                    continue;
                if (Targets(ancestor, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(node))
                    Apply(ancestor, constraint, pins, ancestor);
            }
        }
    }

    /// <param name="within">Only this node's descendants are given the value, by its size.</param>
    static void Apply(LayoutNode owner, XElement constraint, Pins? pins, LayoutNode? keep, LayoutNode? within = null)
    {
        var type = (string?)constraint.Attribute("type") ?? "";
        if (type is "" or "none")
            return;
        var targets = Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType"));
        // A spacing given to all descendants reaches the nodes of descendant points only, not the lines laying out the
        // owner's own (measured: hierarchy5's and hierarchy6's flows, their parts with no space between them, the trees
        // in them sp apart).
        if (type == "sp" && (string?)constraint.Attribute("for") == "des" && constraint.Attribute("forName") == null)
            targets = targets.Where(n => n.Point != owner.Point).ToList();
        if (within != null)
            targets = targets.Intersect(within.Descendants()).ToList();
        if (owner.Bounded.Known && Single(owner, constraint))
            targets = targets.Where(n => n == owner.Bounded.Child).ToList();
        if (targets.Count == 0)
            return;
        var op = (string?)constraint.Attribute("op") ?? "none";
        var fact = Number(constraint, "fact") ?? 1;
        if (double.IsNaN(fact))
            fact = 1;
        var refType = (string?)constraint.Attribute("refType");
        // A bound on a user variable holds nothing (measured: hProcess3's text, h ≤ userT, keeps the height of its font
        // size above the userT its root sets).
        if (op is "lte" or "gte" && refType?.StartsWith("user", StringComparison.Ordinal) == true)
            return;
        // Nor does a bound with a negative factor (measured: list1's negative spaces keep −0.41 of the font size
        // rather than −0.82 of the title's height that their paired bounds would make of them).
        if (op is "lte" or "gte" && fact < 0)
            return;
        // Nor does a composite's bound on where a child stands, or on its size by that of another child (measured: a top at
        // most 0.4 of the composite's width, a height at most 0.6 of the first child's width).
        if (op is "lte" or "gte" && (string?)constraint.Attribute("for") == "ch" && owner.AlgorithmType == "composite"
            && (type is "l" or "t" or "r" or "b" or "ctrX" or "ctrY"
                || type is "w" or "h" && refType is "w" or "h" && (string?)constraint.Attribute("refFor") == "ch"
                    && (string?)constraint.Attribute("refForName") is { Length: > 0 } other && other != (string?)constraint.Attribute("forName")))
            return;

        foreach (var target in targets)
        {
            if (target == keep && Box.Contains(type))
                continue;
            if (pins != null && pins.TryGet(target, type, out var pinned))
            {
                target.Values[type] = pinned;
                // A bound on a font size holds against the size the fitting fixed (measured: CaptionedPictures'
                // descriptions, primFontSz <= their titles', at the titles' fitted size).
                if (!(op is "lte" or "gte" && type is "primFontSz" or "secFontSz"))
                    continue;
            }
            double? value;
            LayoutNode? referenceNode = null;
            if (!string.IsNullOrEmpty(refType) && refType != "none")
            {
                var references = Targets(owner, (string?)constraint.Attribute("refFor"), (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType"));
                // A reference among the targets' peers refers to the same data point where there is one (the node's own
                // value for each of several instances), else to the first.
                var reference = within ?? references.FirstOrDefault(r => r.Point == target.Point) ?? references.FirstOrDefault();
                referenceNode = reference;
                value = reference != null && Referenced(reference, refType, owner) is { } referenced ? referenced * fact : null;
                // The size of a shape changed by hand is so much larger or smaller than what the layout makes it: others that
                // refer to it take what it was without that.
                if (reference != null && refType is "w" or "h" && (reference == target ? type is "w" or "h" : reference != owner))
                    value /= reference.Factor(refType) is > 0 and var theirs ? theirs : 1;
                // A box sized from the font size of a node whose text has a size of its own keeps the size the
                // constraints gave that node (measured: hList1's descriptions, 1.22 of their titles' 65 high below
                // titles of 18 pt; LibreOffice's fill-color-list). Fitted sizes count (sa_all's hList1 and process3).
                if (Box.Contains(type) && refType == "primFontSz" && reference != null
                    && pins != null && pins.TryGet(reference, Fitting.BaseFont, out var unfitted))
                    value = unfitted * fact;
                // A font size nothing sets is the default one (measured: VerticalAccentList's titles, at least their
                // descriptions' size, both shrunk to the titles' 28).
                if (value == null && reference is { AlgorithmType: "tx" } && reference.Text.Count > 0 && refType == "primFontSz")
                    value = TextBody.PrimaryFont(reference) * fact;
                // A reference to a node no instance of which exists takes the value the list would give it (measured:
                // hierarchy4's sibling spaces, half of a top-level space that a single top node has none of).
                if (reference == null && Unplaced(owner, (string?)constraint.Attribute("refForName"), refType, 0) is { } virtualValue)
                    value = virtualValue * fact;
            }
            else if (constraint.Attribute("val") == null)
            {
                // A constraint without a value or reference only gives a value nothing else sets: 0 (measured: process3's
                // text node keeps the height its grandparent gives it; list1's text node has no top margin) — unless an
                // earlier constraint of the same list gives the value, which it then overrides (measured: LinedList's
                // lines, h of every node, then h of the lines without a value, as thin as 0).
                if (op != "equ" && EarlierInList(owner, constraint, target, type))
                {
                    target.Values[type] = 0;
                    continue;
                }
                if (op == "equ" || target.Values.ContainsKey(type))
                    continue;
                // Nor where another constraint gives one, an ancestor's or the node's own bound, in the node's own list
                // one before it (measured: HorizontalActionList's titles, w from their composite rather than 0 from the
                // root, h <= 0.3 w then h, 0.3 w high; arrow5's ring of eight, sibSp then sibSp <= 0.1 h, spaced 0).
                if ((target.FromAncestors.Contains(type)
                        || Before(owner, target, constraint).Any(c => Own(c) && (string?)c.Attribute("type") == type
                            && (c.Attribute("val") != null || (string?)c.Attribute("refType") is { Length: > 0 } and not "none"))))
                    continue;
                value = 0;
            }
            else
            {
                value = Number(constraint, "val");
            }
            if (value is not { } v || double.IsNaN(v))
                continue;
            // A font size that is a share of another is a whole one (measured: subpoints at 0.78 of texts at 0.85 of titles
            // of 37 points in 24 points, 0.78 of 31, not of 31.45; at 0.8 of titles of 42 points they need the room of 27).
            if (type is "primFontSz" or "secFontSz" && refType is "primFontSz" or "secFontSz" && double.IsFinite(v))
                v = Math.Round(v, MidpointRounding.AwayFromZero);
            // Font sizes only shrink: a bound between two nodes' sizes lowers the larger (measured: VerticalAccentList's
            // texts, parent >= child, both at the parent's fitted size).
            if (op == "gte" && type is "primFontSz" or "secFontSz"
                && referenceNode != null && refType == type && fact > 0 && target.Values.TryGetValue(type, out var own) && own < v)
            {
                referenceNode.Values[type] = own / fact;
                continue;
            }
            if (type is "w" or "h")
                v *= target.Factor(type);
            switch (op)
            {
                // A bound on a value the others derive (w from l and r) holds it only where they break it (measured:
                // VerticalCurvedList's text, w ≥ h, spans from its l to its r).
                case "gte":
                    if (target.Values.TryGetValue(type, out var low))
                        target.Values[type] = Math.Max(low, v);
                    else if (Get(target, type) is { } derivedLow)
                    {
                        if (derivedLow < v)
                            target.Values[type] = v;
                    }
                    else
                        target.Values[type] = v;
                    break;
                case "lte" when BoundOnly(target, type) && !BareBefore(owner, target, constraint, type) && !(pins != null && pins.TryGet(target, type, out _)):
                    // A value only its bounds give follows them (measured: HorizontalActionList's titles, h <= 0.3 w, as
                    // their width changes), unless fitting fixed it (CaptionedPictures' descriptions, shrunk below their
                    // titles' size).
                    target.Values[type] = v;
                    break;
                case "lte":
                    if (target.Values.TryGetValue(type, out var high))
                    {
                        target.Values[type] = Math.Min(high, v);
                        if (high > v + 1e-9)
                            Follow(owner, target, type);
                    }
                    else if (Get(target, type) is { } derivedHigh)
                    {
                        if (derivedHigh > v)
                            target.Values[type] = v;
                    }
                    else
                        target.Values[type] = v;
                    break;
                default:
                    target.Values[type] = v;
                    break;
            }
        }
    }

    /// <summary>
    /// The value a list's constraints would give a named node of which no instance exists, from the list's own values
    /// (a size of the owner times the factor, or a further named node's), or null.
    /// </summary>
    static double? Unplaced(LayoutNode owner, string? name, string type, int depth)
    {
        if (string.IsNullOrEmpty(name) || depth > 4)
            return null;
        foreach (var constraint in owner.Constraints)
        {
            if ((string?)constraint.Attribute("forName") != name || (string?)constraint.Attribute("type") != type || Bound(constraint))
                continue;
            var fact = Number(constraint, "fact") is { } f && !double.IsNaN(f) ? f : 1;
            if (Number(constraint, "val") is { } v && !double.IsNaN(v) && constraint.Attribute("refType") == null)
                return v;
            var refType = (string?)constraint.Attribute("refType");
            if (string.IsNullOrEmpty(refType) || refType == "none")
                continue;
            var refFor = (string?)constraint.Attribute("refFor");
            if (refFor is null or "" or "self")
                return Get(owner, refType) is { } own ? own * fact : null;
            var references = Targets(owner, refFor, (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType"));
            if (references.FirstOrDefault() is { } reference)
                return Get(reference, refType) is { } referenced ? referenced * fact : null;
            return Unplaced(owner, (string?)constraint.Attribute("refForName"), refType, depth + 1) is { } chained ? chained * fact : null;
        }
        return null;
    }

    /// <summary>Whether a constraint of the list before the given one gives a target's value of a type.</summary>
    static bool EarlierInList(LayoutNode owner, XElement constraint, LayoutNode target, string type)
    {
        foreach (var earlier in owner.Constraints)
        {
            if (earlier == constraint)
                return false;
            if ((string?)earlier.Attribute("type") != type || Bound(earlier)
                || earlier.Attribute("val") == null && (string?)earlier.Attribute("refType") is null or "" or "none")
                continue;
            if (Targets(owner, (string?)earlier.Attribute("for"), (string?)earlier.Attribute("forName"), (string?)earlier.Attribute("ptType")).Contains(target))
                return true;
        }
        return false;
    }

    /// <summary>
    /// The constraints of a node's own list that come before the given one when the list is the node's own (all of them
    /// otherwise): a constraint without a value only yields to those (see Apply).
    /// </summary>
    static IEnumerable<XElement> Before(LayoutNode owner, LayoutNode target, XElement constraint) =>
        owner == target && target.Constraints.IndexOf(constraint) is >= 0 and var index ? target.Constraints.Take(index) : target.Constraints;

    /// <summary>Whether a node's own list gives it a value of a type by a constraint without value before the given bound (that 0 holds).</summary>
    static bool BareBefore(LayoutNode owner, LayoutNode target, XElement bound, string type) =>
        owner == target && target.Constraints.IndexOf(bound) is > 0 and var index
        && target.Constraints.Take(index).Any(c => Own(c) && !Bound(c) && (string?)c.Attribute("type") == type
            && c.Attribute("val") == null && (string?)c.Attribute("refType") is null or "" or "none");

    /// <summary>Whether only bounds give a node's value of a type: no ancestor and no own constraint sets it.</summary>
    static bool BoundOnly(LayoutNode node, string type) =>
        !node.FromAncestors.Contains(type)
        && !node.Constraints.Any(c => Own(c) && !Bound(c) && (string?)c.Attribute("type") == type
            && (c.Attribute("val") != null || (string?)c.Attribute("refType") is { Length: > 0 } and not "none"));

    /// <summary>
    /// Keeps a node's values that an equ constraint of the list makes equal (h equ w of the same node) equal when a bound
    /// lowers one of them (measured: vList3's pictures, h = w bounded by the row's height, as wide as high).
    /// </summary>
    static void Follow(LayoutNode owner, LayoutNode target, string type)
    {
        foreach (var constraint in owner.Constraints)
        {
            if ((string?)constraint.Attribute("op") != "equ" || (string?)constraint.Attribute("type") != type
                || (string?)constraint.Attribute("refType") is not { Length: > 0 } refType || refType == type)
                continue;
            if (!Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(target)
                || !Targets(owner, (string?)constraint.Attribute("refFor"), (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType")).Contains(target))
                continue;
            var fact = Number(constraint, "fact") is { } f && double.IsFinite(f) && f != 0 ? f : 1;
            target.Values[refType] = target.Values[type] / fact;
        }
    }

    /// <summary>
    /// The smallest bound the lte constraints set on a node's value (its own and those of its ancestors that target it),
    /// or null: text fitting lets a node grow only that far (measured: process3's text node, h ≤ 0.4 w, shrinks its font).
    /// </summary>
    public static double? UpperBound(LayoutNode node, string type)
    {
        double? bound = null;
        for (var owner = node; owner != null; owner = owner.Parent)
        {
            foreach (var constraint in owner.Constraints)
            {
                if ((string?)constraint.Attribute("op") != "lte" || (string?)constraint.Attribute("type") != type)
                    continue;
                if (((string?)constraint.Attribute("refType"))?.StartsWith("user", StringComparison.Ordinal) == true)
                    continue;
                if (!Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(node))
                    continue;
                var fact = Number(constraint, "fact") is { } f && !double.IsNaN(f) ? f : 1;
                double? value = null;
                if ((string?)constraint.Attribute("refType") is { Length: > 0 } refType && refType != "none")
                {
                    var references = Targets(owner, (string?)constraint.Attribute("refFor"), (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType"));
                    var reference = references.FirstOrDefault(r => r.Point == node.Point) ?? references.FirstOrDefault();
                    if (reference != null && Get(reference, refType) is { } referenced)
                        value = referenced * fact;
                }
                else if (Number(constraint, "val") is { } v && !double.IsNaN(v))
                    value = v;
                if (value is { } upper)
                    bound = bound is { } b ? Math.Min(b, upper) : upper;
            }
        }
        return bound;
    }

    /// <summary>
    /// The value a constraint refers to: the reference's laid-out width or height once the layout has placed it (other
    /// than the declaring node, whose box is being given), else its value (measured: hierarchy5's background columns
    /// 1.2 times as wide as its first level's shapes as the fitted tree draws them; process3's description below its
    /// title's height after the title's bound).
    /// </summary>
    static double? Referenced(LayoutNode reference, string type, LayoutNode owner)
    {
        if (reference.Placed && reference != owner && type is "w" or "h")
        {
            // Without the node's own offset (measured: target3's rectangles, as high as their circles and offset like
            // them, offset once).
            var size = type == "w" ? reference.W : reference.H;
            if (reference.Values.TryGetValue(type + "Off", out var offset) && double.IsFinite(offset))
                size -= offset;
            return size;
        }
        // An edge or center of a placed node where its values give none: its box in its parent's (measured: venn2's
        // inner circles centered on the outer one and ending at its bottom, which only its size places).
        if (reference.Placed && reference != owner && reference.Parent is { } parent
            && Get(reference, type) is null && type is "l" or "t" or "r" or "b" or "ctrX" or "ctrY")
        {
            // Of a shape changed by hand the box the layout gave it, about the same middle.
            var (w, h) = (reference.W / (reference.FactorX > 0 ? reference.FactorX : 1), reference.H / (reference.FactorY > 0 ? reference.FactorY : 1));
            var (x, y) = (reference.X - parent.X + (reference.W - w) / 2, reference.Y - parent.Y + (reference.H - h) / 2);
            return type switch
            {
                "l" => x,
                "t" => y,
                "r" => x + w,
                "b" => y + h,
                "ctrX" => x + w / 2,
                _ => y + h / 2,
            };
        }
        return Get(reference, type);
    }

    /// <summary>
    /// The value a node's own constraint on a type refers to (w = 0.1 userW: userW), or null where it refers to none: a
    /// rule's factor applies to it.
    /// </summary>
    public static double? Reference(LayoutNode node, string type)
    {
        foreach (var constraint in node.Constraints)
        {
            if (!Own(constraint) || Bound(constraint) || (string?)constraint.Attribute("type") != type
                || (string?)constraint.Attribute("refType") is not { Length: > 0 } refType || refType == "none")
                continue;
            var references = Targets(node, (string?)constraint.Attribute("refFor"), (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType"));
            return references.FirstOrDefault() is { } reference ? Get(reference, refType) : null;
        }
        return null;
    }

    /// <summary>
    /// The value the constraint giving a node a value refers to, before its factor: the last of an owner's (an ancestor
    /// whose rule applies to the node) that targets it, else the node's own; null where it refers to none (measured:
    /// radial5's nodes, w 1.25 of the middle circle's, a rule taking them to 1, 0.9 … of it as they grow more).
    /// </summary>
    public static double? Reference(LayoutNode owner, LayoutNode node, string type)
    {
        foreach (var constraint in Enumerable.Reverse(owner.Constraints))
        {
            if (Bound(constraint) || (string?)constraint.Attribute("type") != type
                || (string?)constraint.Attribute("refType") is not { Length: > 0 } refType || refType == "none"
                || !Targets(owner, (string?)constraint.Attribute("for"), (string?)constraint.Attribute("forName"), (string?)constraint.Attribute("ptType")).Contains(node))
                continue;
            var references = Targets(owner, (string?)constraint.Attribute("refFor"), (string?)constraint.Attribute("refForName"), (string?)constraint.Attribute("refPtType"));
            var reference = references.FirstOrDefault(r => r.Point == node.Point) ?? references.FirstOrDefault();
            return reference != null ? Get(reference, refType) : null;
        }
        return Reference(node, type);
    }

    /// <summary>A value of a node: set by a constraint, or derived (r = l + w, ctrX = l + w / 2 …).</summary>
    public static double? Get(LayoutNode node, string type)
    {
        if (node.Values.TryGetValue(type, out var value))
            return value;
        var v = node.Values;
        // Derived from the values as moved by their offsets (measured: AccentedPicture's maxNode, l = r of the picture
        // moved by lOff, as wide as from there to r).
        double? Has(string key) => v.TryGetValue(key, out var x) ? (node.Factor(key) is > 0 and var factor ? x / factor : x) + (v.TryGetValue(key + "Off", out var o) && double.IsFinite(o) ? o : 0) : null;
        return type switch
        {
            "r" when Has("l") is { } l && Has("w") is { } w => l + w,
            "b" when Has("t") is { } t && Has("h") is { } h => t + h,
            "ctrX" when Has("l") is { } l && Has("w") is { } w => l + w / 2,
            "ctrY" when Has("t") is { } t && Has("h") is { } h => t + h / 2,
            "w" when Has("l") is { } l && Has("r") is { } r => r - l,
            "h" when Has("t") is { } t && Has("b") is { } b => b - t,
            "l" when Has("r") is { } r && Has("w") is { } w => r - w,
            "t" when Has("b") is { } b && Has("h") is { } h => b - h,
            // From the center (measured: AccentedPicture's descriptions from the right of their pictures, placed by
            // their centers).
            "r" when Has("ctrX") is { } cx && Has("w") is { } w => cx + w / 2,
            "l" when Has("ctrX") is { } cx && Has("w") is { } w => cx - w / 2,
            "b" when Has("ctrY") is { } cy && Has("h") is { } h => cy + h / 2,
            "t" when Has("ctrY") is { } cy && Has("h") is { } h => cy - h / 2,
            "ctrX" when Has("r") is { } r && Has("w") is { } w => r - w / 2,
            "ctrY" when Has("b") is { } b && Has("h") is { } h => b - h / 2,
            "ctrX" when Has("l") is { } l && Has("r") is { } r => (l + r) / 2,
            "ctrY" when Has("t") is { } t && Has("b") is { } b => (t + b) / 2,
            "w" when Has("ctrX") is { } cx && Has("l") is { } l => 2 * (cx - l),
            "w" when Has("ctrX") is { } cx && Has("r") is { } r => 2 * (r - cx),
            "h" when Has("ctrY") is { } cy && Has("t") is { } t => 2 * (cy - t),
            "h" when Has("ctrY") is { } cy && Has("b") is { } b => 2 * (b - cy),
            _ => null,
        };
    }
}
