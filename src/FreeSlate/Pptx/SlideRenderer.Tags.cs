using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pptx;

// Which shape of a slide each piece of its drawing belongs to: what the tags of a PDF are made of (see SlideTags).
public sealed partial class SlideRenderer
{
    /// <summary>Whether the slide's shapes and texts say what of the slide they draw (see TagItem); the background, the master's and the layout's shapes only decorate it.</summary>
    internal bool Tagging { get; init; }

    /// <summary>The group with a description that the shapes drawn now stand in, which stands for those without words of their own.</summary>
    XElement? described;

    /// <summary>Whether the shapes drawn now stand in a group that only decorates the slide.</summary>
    bool decorating;

    /// <summary>What a shape is drawn from in a list of items, and what stood around it.</summary>
    readonly record struct Telling(int From, XElement? Described, bool Decorating);

    /// <summary>What comes before a shape's drawing: its text's paragraphs say themselves what they are.</summary>
    Telling Meet(XElement shape, List<SceneItem> items, bool isSlide)
    {
        var before = new Telling(items.Count, described, decorating);
        if (!Tagging || !isSlide)
            return before;
        decorating |= SlideTags.Decorates(shape);
        text.Tagged = decorating || copy is Copy.Picture or Copy.Caster ? null : shape.Name.LocalName switch
        {
            "sp" => shape.Element(Ns.P + "txBody"),
            // Its renderer gives the cells' texts one by one.
            "graphicFrame" => shape.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Ns.A + "tbl"),
            _ => null,
        };
        if (shape.Name.LocalName == "grpSp" && SlideTags.Description(shape) != null)
            described = shape;
        return before;
    }

    /// <summary>What comes behind it: the shape's own drawing is said to be the shape's, but where it only frames a text or a table.</summary>
    void Said(Telling before, XElement shape, string part, List<SceneItem> items, bool isSlide)
    {
        if (!Tagging || !isSlide)
            return;
        var (group, decoration) = (described, decorating);
        (text.Tagged, described, decorating) = (null, before.Described, before.Decorating);
        if (decoration || copy is Copy.Picture or Copy.Caster || shape.Name.LocalName == "grpSp" || items.Count == before.From)
            return;
        var drawn = items.GetRange(before.From, items.Count - before.From);
        var body = shape.Element(Ns.P + "txBody");
        var table = shape.Descendants(Ns.A + "tbl").Any();
        var words = table ? null : SlideTags.Description(shape);
        object? owner = words != null ? shape
            : table ? null
            : body != null && SlideTags.Says(body) ? Tells(drawn) ? null : body
            : group ?? shape;
        if (owner == null)
        {
            // The frame leads somewhere, not its text: the link belongs to the element that holds the text.
            foreach (var box in drawn.OfType<BoxItem>())
            {
                for (var i = box.Items.Count - 1; i >= 0; i--)
                {
                    if (box.Items[i] is LinkAreaItem area)
                    {
                        box.Items.Insert(i + 1, TagItem.End);
                        box.Items.Insert(i, new TagItem(new TagKey(shape, TagPart.Content, area.Link)));
                    }
                }
            }
            return;
        }
        // The parts of a diagram can be read only as long as the presentation is open.
        words ??= shape.Name.LocalName == "graphicFrame" ? DiagramWords.Of(shape, slide.Presentation.Package, part, slide.Presentation.Load) : null;
        items.Insert(before.From, new TagItem(new TagKey(owner) { Says = words }) { Area = Around(drawn) });
        items.Add(TagItem.End);
    }

    /// <summary>Whether something drawn says itself what of the slide it is.</summary>
    static bool Tells(List<SceneItem> items) => items.Exists(i => i is TagItem { Key.Owner: not null } || i is IHoldsItems holder && Tells(holder.Items));

    /// <summary>The box round shapes, as far as they are boxes, in the units of what they stand in.</summary>
    static (double X, double Y, double Width, double Height)? Around(List<SceneItem> drawn)
    {
        var corners = new List<(double X, double Y)>();
        foreach (var box in drawn.OfType<BoxItem>())
        {
            if (box.Size is not var (w, h))
                continue;
            var matrix = box.Transform ?? Matrix.Identity;
            corners.AddRange([matrix.Map((0, 0)), matrix.Map((w, 0)), matrix.Map((0, h)), matrix.Map((w, h))]);
        }
        if (corners.Count == 0)
            return null;
        var (x, y) = (corners.Min(c => c.X), corners.Min(c => c.Y));
        return (x, y, corners.Max(c => c.X) - x, corners.Max(c => c.Y) - y);
    }
}
