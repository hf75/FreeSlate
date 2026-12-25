using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The anchors of a drawing's objects. Most stand in the drawing itself; what newer versions of Excel know stands in an
/// alternative (mc:AlternateContent) with what older ones show for it, or with nothing: so the places of form controls,
/// ActiveX controls and embedded objects, and shapes with equations. The branch Excel takes is the one that counts: the
/// first choice with an anchor.
/// </summary>
static class DrawingAnchors
{
    static readonly XName Alternate = MarkupCompatibility.Mc + "AlternateContent", Choice = MarkupCompatibility.Mc + "Choice";

    /// <summary>Whether an element is an anchor: by cells, by a place on the sheet, or in a chart.</summary>
    public static bool Is(XElement element) => element.Name.LocalName is "twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor" or "relSizeAnchor" or "absSizeAnchor";

    /// <summary>The anchors of the objects a drawing shows, in the order they lie.</summary>
    public static IEnumerable<XElement> Of(XElement root)
    {
        foreach (var child in root.Elements())
        {
            if (Is(child))
                yield return child;
            else if (child.Name == Alternate && Branch(child) is { } branch)
            {
                foreach (var anchor in branch.Elements().Where(Is))
                    yield return anchor;
            }
        }
    }

    /// <summary>All anchors of a drawing, those for older versions of Excel too: what moves the cells moves them alike.</summary>
    public static IEnumerable<XElement> All(XElement root) =>
        root.Elements().SelectMany(child => Is(child) ? [child] : child.Name == Alternate ? child.Elements().Elements().Where(Is) : Enumerable.Empty<XElement>());

    static XElement? Branch(XElement alternate) =>
        alternate.Elements(Choice).FirstOrDefault(c => c.Elements().Any(Is)) ?? alternate.Elements().FirstOrDefault(c => c.Elements().Any(Is));

    /// <summary>What an anchor stands in at the top of its drawing: itself, or the alternative it is a branch of.</summary>
    public static XElement Whole(XElement anchor) => anchor.Parent is { Parent: { } alternate } && alternate.Name == Alternate ? alternate : anchor;

    /// <summary>The anchors of the same object in the other branches of its alternative.</summary>
    public static IEnumerable<XElement> Others(XElement anchor)
    {
        var whole = Whole(anchor);
        if (whole == anchor)
            return [];
        var nth = anchor.ElementsBeforeSelf().Count(Is);
        return whole.Elements().Where(b => b != anchor.Parent).Select(b => b.Elements().Where(Is).ElementAtOrDefault(nth)).OfType<XElement>().ToList();
    }

    /// <summary>Marks every anchor of a drawing with the number its object has among those of the sheet, which stays with it when alternatives are resolved.</summary>
    public static void Number(XElement root)
    {
        var next = 0;
        foreach (var child in root.Elements())
        {
            if (Is(child))
                child.AddAnnotation(new Place(next++));
            else if (child.Name == Alternate && Branch(child) is { } branch)
            {
                foreach (var other in child.Elements())
                {
                    var nth = 0;
                    foreach (var anchor in other.Elements().Where(Is))
                        anchor.AddAnnotation(new Place(next + nth++));
                }
                next += branch.Elements().Count(Is);
            }
        }
    }

    /// <summary>
    /// Puts what older versions of Excel have nothing for into the drawing itself, in the place of its alternative, whose
    /// fallback is empty: the anchors of pictures of cells and of groups with form controls, such pictures in a group.
    /// </summary>
    public static void Settle(XElement root)
    {
        foreach (var alternate in root.Descendants(Alternate).ToList())
        {
            if (alternate.Parent is not { } parent || parent != root && parent.Name.LocalName != "grpSp" || alternate.Elements(MarkupCompatibility.Mc + "Fallback").Elements().Any()
                || alternate.Elements(Choice).FirstOrDefault(c => c.HasElements) is not { } choice)
                continue;
            // Moved, not copied: the anchors keep the numbers they were given.
            var held = choice.Elements().ToList();
            held.ForEach(h => h.Remove());
            alternate.ReplaceWith(held);
        }
    }

    /// <summary>The number Number gave an anchor; -1 for one without.</summary>
    public static int NumberOf(XElement anchor) => anchor.Annotation<Place>()?.Index ?? -1;

    sealed record Place(int Index);
}
