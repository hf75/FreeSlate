using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx.SmartArt;

/// <summary>Where a new point of a diagram goes, seen from another one.</summary>
public enum PointPosition
{
    /// <summary>Behind the point while the layout wants more there, else below it or below the first point that has room.</summary>
    Default = 1,
    /// <summary>Behind the point, on its level.</summary>
    After = 2,
    /// <summary>Before the point, on its level.</summary>
    Before = 3,
    /// <summary>In the place of the point, which goes below the new one.</summary>
    Above = 4,
    /// <summary>Below the point, behind those that are there.</summary>
    Below = 5,
}

/// <summary>
/// Where Office puts a new point of a diagram, and where it refuses one. Its layouts say how many points each may have
/// below it (chMax) and up to how many it likes to have there (chPref), as variables of the layout node that shows the
/// point's words; beyond that a point must not become a mere line in the shape of the point above it. Found from what
/// Excel answered for all 159 layouts, each asked at its points of every level: the same place in all but three questions
/// of some 2,500.
/// </summary>
static class PointPlaces
{
    /// <summary>Layouts of Office's in which a new point at the top brings one below it along (measured).</summary>
    static readonly HashSet<string> Paired = new(StringComparer.OrdinalIgnoreCase)
    {
        "AlternatingCircleProcess", "BulletTimeline", "BulletTimelineInverted", "MeetTheTeam", "MeetTheTeamCard", "MeetTheTeamCardVertical", "MeetTheTeamOval", "NumberedDotsHorizontal",
        "NumberedDotsVertical", "SmallDotsHorizontal", "SmallDotsVertical", "TextCardShortLine", "TextCardShortLineNumber", "TextCardShortLineQuote", "TextCardShortLineWide", "TextCardSideLineIcon",
        "TextCardSideLineNumbered", "TextCardSideLineQuote", "TextCardSideLineWideImage",
    };

    /// <summary>How the layout shows the points as they are.</summary>
    sealed class View
    {
        readonly Dictionary<string, string> shownWith = new(StringComparer.Ordinal);
        readonly Dictionary<string, (int Most, int Wished)> limits = new(StringComparer.Ordinal);
        readonly HashSet<string> listing = new(StringComparer.Ordinal);
        readonly Dictionary<string, int> levels;

        public View(XElement layout, PointTree tree)
        {
            var root = new LayoutTree(layout, new DataModel(tree.Element)).Root;
            levels = tree.All.ToDictionary(p => p.Id, p => p.Level, StringComparer.Ordinal);
            HasAssistants = root.Variables.GetValueOrDefault("orgChart") is "1" or "true";
            foreach (var node in root.Descendants().Prepend(root))
            {
                var first = node.Text.FirstOrDefault();
                var drawn = (string?)node.Shape?.Attribute("type") is { } type && type != "none";
                if (first != null && drawn)
                {
                    foreach (var point in node.Text)
                    {
                        if (point.Id == first.Id)
                            shownWith[point.Id] = first.Id;
                        else
                            shownWith.TryAdd(point.Id, first.Id);
                    }
                    if (((string?)node.PresOf?.Attribute("axis") ?? "").Contains("des", StringComparison.Ordinal))
                        listing.Add(first.Id);
                }
                if ((node == root ? tree.Document.Id : drawn ? first?.Id : null) is { } of && (node.Variables.ContainsKey("chMax") || node.Variables.ContainsKey("chPref")))
                    limits.TryAdd(of, (Number(node, "chMax"), Number(node, "chPref")));
            }
        }

        static int Number(LayoutNode node, string name) =>
            node.Variables.TryGetValue(name, out var text) && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : -1;

        /// <summary>Whether points can be assistants: in the chart of an organization.</summary>
        public bool HasAssistants { get; }

        /// <summary>The first point of the shape that shows a point; null for one that is not shown.</summary>
        public string? ShownWith(TreePoint point) => shownWith.GetValueOrDefault(point.Id);

        /// <summary>Whether the shape of a point lists those below it, too.</summary>
        public bool Lists(TreePoint point) => listing.Contains(point.Id);

        /// <summary>Whether another point may come below a point, or is wanted there.</summary>
        public bool HasRoom(TreePoint parent, int count, bool wanted) =>
            !limits.TryGetValue(parent.Id, out var limit) || (limit.Most < 0 || count < limit.Most) && (!wanted || limit.Wished < 0 || count < limit.Wished);

        public int Count(TreePoint parent) => parent.Children.Count(c => !c.IsAssistant && shownWith.ContainsKey(c.Id));

        /// <summary>Whether a point is more than a line in the shape of a point of another level.</summary>
        public bool Stands(TreePoint point) => ShownWith(point) is not { } first || levels.GetValueOrDefault(first) == point.Level;
    }

    /// <summary>Adds a point where Office would put it; null where Office refuses.</summary>
    /// <param name="layout">The layout's definition (dgm:layoutDef).</param>
    /// <param name="tree">The points, changed where one is added.</param>
    /// <param name="at">The point the place is told by, or the document.</param>
    /// <param name="position">The place.</param>
    /// <param name="assistant">Whether the new point is an assistant of the one it is told by.</param>
    /// <param name="language">The language of its words.</param>
    public static TreePoint? Add(XElement layout, PointTree tree, TreePoint at, PointPosition position, bool assistant, string language)
    {
        var view = new View(layout, tree);
        // A line in the shape of another point stands for that point.
        if (at.Parent != null && !view.Stands(at))
        {
            if (assistant || position is PointPosition.Above or PointPosition.Below)
                return null;
            at = tree.Find(view.ShownWith(at)!)!;
        }
        TreePoint? Tried(TreePoint parent, int place, bool wanted, bool assists = false)
        {
            if (!assists && !view.HasRoom(parent, view.Count(parent), wanted) || view.Lists(parent))
                return null;
            var added = tree.Insert(parent, place, assists, language);
            if (new View(layout, tree).Stands(added))
                return Accompanied(added);
            tree.Delete(added);
            return null;
        }
        // Breadth first: the point itself, those below it, those below them.
        TreePoint? Under(TreePoint from)
        {
            var open = new Queue<TreePoint>([from]);
            while (open.TryDequeue(out var point))
            {
                if (Tried(point, point.Children.Count, wanted: true) is { } added)
                    return added;
                foreach (var child in point.Children.Where(c => !c.IsAssistant))
                    open.Enqueue(child);
            }
            return null;
        }
        TreePoint Accompanied(TreePoint added)
        {
            if (added.Level == 1 && (string?)layout.Attribute("uniqueId") is { } id && Paired.Contains(id[(id.LastIndexOf('/') + 1)..]))
                tree.Insert(added, added.Children.Count, language: language);
            return added;
        }

        if (assistant)
            return view.HasAssistants && at.Parent != null && position == PointPosition.Default ? Tried(at, at.Children.Count, wanted: false, assists: true) : null;
        if (at.Parent is not { } parent)
            return position == PointPosition.Default ? Under(at) : null;
        var place = ((List<TreePoint>)parent.Children).IndexOf(at);
        switch (position)
        {
            case PointPosition.Default:
                return Tried(parent, place + 1, wanted: true, at.IsAssistant) ?? Under(at);
            case PointPosition.After:
                return Tried(parent, place + 1, wanted: false, at.IsAssistant);
            case PointPosition.Before:
                return Tried(parent, place, wanted: false, at.IsAssistant);
            case PointPosition.Below:
                return Tried(at, at.Children.Count, wanted: false);
            case PointPosition.Above:
            {
                if (at.Children.Any(view.Lists))
                    return null;
                var above = tree.InsertAbove(at, language);
                var after = new View(layout, tree);
                if (after.HasRoom(above, 0, wanted: false) && at.Descendants().Prepend(at).All(p => after.Stands(p) && (p.Children.Count == 0 || after.HasRoom(p, 0, wanted: false))))
                    return Accompanied(above);
                tree.Delete(above);
                return null;
            }
            default:
                return null;
        }
    }
}
