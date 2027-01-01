using System.Xml.Linq;

namespace FreeSlate.Docx;

/// <summary>
/// What an element the reader made itself was made of: a cell that shows the data it is bound to, or the paragraphs a computed field
/// goes over, joined into one. By it a change finds the elements of the file again (see Stretch.Find).
/// </summary>
sealed class CopyOf
{
    readonly IReadOnlyList<XElement> elements;

    CopyOf(IReadOnlyList<XElement> elements) => this.elements = elements;

    /// <summary>A copy of an element in which every element knows the one it was made of.</summary>
    public static XElement Make(XElement element)
    {
        var copy = new XElement(element);
        foreach (var (made, source) in copy.DescendantsAndSelf().Zip(element.DescendantsAndSelf()))
            made.AddAnnotation(new CopyOf([Source(source)]));
        return copy;
    }

    /// <summary>Notes in a paragraph which ones were joined into it.</summary>
    public static void Join(XElement paragraph, IEnumerable<XElement> paragraphs) => paragraph.AddAnnotation(new CopyOf([.. paragraphs.Select(Source)]));

    /// <summary>The element of the file an element was made of; one that was read from the file itself is its own.</summary>
    public static XElement Source(XElement element) => element.Annotation<CopyOf>()?.elements[0] ?? element;

    /// <summary>The paragraphs of the file that were joined into one; null for a paragraph that stands in the file as it is.</summary>
    public static IReadOnlyList<XElement>? Parts(XElement paragraph) => paragraph.Annotation<CopyOf>()?.elements is { Count: > 1 } parts ? parts : null;
}
