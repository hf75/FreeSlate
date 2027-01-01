using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>A section of a presentation: a stretch of its slides with a name, which the pane of slides folds together.</summary>
/// <param name="Id">What the members that change sections know it by; it stays the section's when others come and go.</param>
/// <param name="Slides">Its slides by their ids, in order; none for an empty section.</param>
public sealed record SlideSection(string Id, string Name, IReadOnlyList<uint> Slides);

// The sections of a presentation (catalog: presentation.sections), as PowerPoint's object model divides them (PowerPoint 365).
public sealed partial class PresentationDocument
{
    const string SectionsExtension = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";
    static readonly XNamespace P14 = SlideList.P14;

    /// <summary>What PowerPoint calls the section of the slides before the first one that was made.</summary>
    const string FirstSection = "Default Section";

    static uint SlideIn(XElement entry) => entry.Long("id") is >= 0 and <= uint.MaxValue and var id ? (uint)id : 0;

    /// <summary>The sections in their order; none where the presentation is not divided.</summary>
    public IReadOnlyList<SlideSection> Sections
    {
        get
        {
            var there = slides.Select(s => s.Id).ToHashSet();
            return [.. RootOf(context.PresentationPart).Descendants(P14 + "section").Select(s => new SlideSection(s.Str("id") ?? "", s.Str("name") ?? "", [.. s.Descendants(P14 + "sldId").Select(SlideIn).Where(there.Contains)]))];
        }
    }

    static XElement NewSection(string name, IEnumerable<XElement> entries) => new(P14 + "section", new XAttribute("name", name), new XAttribute("id", NewId()), new XElement(P14 + "sldIdLst", entries));

    /// <summary>A new number of a kind Office gives what has to be told apart from all others.</summary>
    static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>The list of sections, made with one of all slides where the presentation has none.</summary>
    XElement Divided(XElement root)
    {
        if (root.Descendants(P14 + "sectionLst").FirstOrDefault() is { } known)
        {
            if (!known.Elements(P14 + "section").Any())
                known.Add(NewSection(FirstSection, Entries()));
            return known;
        }
        IEnumerable<XElement> Entries() => slides.Select(s => new XElement(P14 + "sldId", new XAttribute("id", s.Id)));
        var list = new XElement(P14 + "sectionLst", new XAttribute(XNamespace.Xmlns + "p14", P14.NamespaceName), NewSection(FirstSection, Entries()));
        var extensions = root.Element(Ns.P + "extLst");
        if (extensions == null)
            root.Add(extensions = new XElement(Ns.P + "extLst"));
        extensions.AddFirst(new XElement(Ns.P + "ext", new XAttribute("uri", SectionsExtension), list));
        return list;
    }

    static XElement SectionOf(XElement root, string section) =>
        root.Descendants(P14 + "section").FirstOrDefault(s => (string?)s.Attribute("id") == section) ?? throw new ArgumentException($"The presentation has no section {section}.", nameof(section));

    static string Called(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return name.Any(char.IsControl) ? throw new ArgumentException("The name of a section is one line of text.", nameof(name)) : name;
    }

    /// <summary>
    /// Begins a section at a slide: it takes this slide and those after it from the section they were in. In a presentation without sections the slides before it make one of their own, "Default Section".
    /// </summary>
    /// <param name="first">The slide it begins at; left out it begins after the last and is empty.</param>
    /// <returns>The id of the section.</returns>
    public string AddSection(string name, uint? first = null) => Edited(edit =>
    {
        Called(name);
        var root = edit.Root(context.PresentationPart);
        var had = root.Descendants(P14 + "section").Any();
        if (first is not { } slide)
        {
            var list = Divided(root);
            if (!had && slides.Count == 0)
                list.Elements(P14 + "section").Remove();
            var empty = NewSection(name, []);
            list.Add(empty);
            return empty.Str("id")!;
        }
        _ = SlideOf(slide);
        var sections = Divided(root);
        var entry = Section(sections, slide) ?? throw new InvalidOperationException("The slide is in no section, which PowerPoint would call a damaged file.");
        var from = entry.Ancestors(P14 + "section").First();
        var moved = entry.ElementsAfterSelf(P14 + "sldId").Prepend(entry).ToList();
        var whole = !entry.ElementsBeforeSelf(P14 + "sldId").Any();
        moved.ForEach(e => e.Remove());
        var made = NewSection(name, moved);
        from.AddAfterSelf(made);
        // Before the first slide there is nothing that would have to be a section of its own.
        if (!had && whole)
            from.Remove();
        return made.Str("id")!;
    });

    public void RenameSection(string section, string name) => Edited(edit => SectionOf(edit.Root(context.PresentationPart), section).SetAttributeValue("name", Called(name)));

    /// <summary>Moves a section with its slides to another place among the sections (the index it gets).</summary>
    public void MoveSection(string section, int index) => Edited(edit =>
    {
        var root = edit.Root(context.PresentationPart);
        var moved = SectionOf(root, section);
        var others = moved.Parent!.Elements(P14 + "section").Where(s => s != moved).ToList();
        if (index < 0 || index > others.Count)
            throw new ArgumentOutOfRangeException(nameof(index), index, $"The presentation has {others.Count + 1} sections, counted from 0.");
        moved.Remove();
        if (index < others.Count)
            others[index].AddBeforeSelf(moved);
        else
            others[^1].AddAfterSelf(moved);
        // The slides stand in the order of the sections.
        var list = root.Element(Ns.P + "sldIdLst");
        if (list == null)
            return;
        var order = moved.Parent!.Descendants(P14 + "sldId").Select(SlideIn).ToList();
        var entries = list.Elements(Ns.P + "sldId").Select((e, i) => (Entry: e, At: order.IndexOf(SlideIn(e)) is >= 0 and var at ? at : order.Count + i)).OrderBy(e => e.At).Select(e => e.Entry).ToList();
        if (entries.SequenceEqual(list.Elements(Ns.P + "sldId")))
            return;
        entries.ForEach(e => e.Remove());
        list.AddFirst(entries);
    });

    /// <summary>Takes a section away. Its slides go to the one before it, the last section's away leaves the presentation undivided; or they are deleted with it.</summary>
    /// <param name="withSlides">Whether its slides are deleted, too.</param>
    /// <exception cref="InvalidOperationException">It is the first of several: there is none before it its slides could go to.</exception>
    public void DeleteSection(string section, bool withSlides = false) => Edited(edit =>
    {
        var root = edit.Root(context.PresentationPart);
        var gone = SectionOf(root, section);
        var (before, entries) = (gone.ElementsBeforeSelf(P14 + "section").LastOrDefault(), gone.Descendants(P14 + "sldId").ToList());
        if (withSlides)
        {
            foreach (var slide in entries.Select(SlideIn).Where(id => slides.Any(s => s.Id == id)).ToList())
                DeleteSlide(slide);
        }
        else if (before == null && gone.ElementsAfterSelf(P14 + "section").Any() && entries.Count > 0)
            throw new InvalidOperationException("The slides of the first section have no section before it to go to: delete the ones after it first, or this one with its slides.");
        else if (before != null)
        {
            entries.ForEach(e => e.Remove());
            var list = before.Element(P14 + "sldIdLst");
            if (list == null)
                before.AddFirst(list = new XElement(P14 + "sldIdLst"));
            list.Add(entries);
        }
        var all = gone.Parent!;
        gone.Remove();
        if (!all.Elements(P14 + "section").Any() && all.Parent is { } extension)
        {
            var extensions = extension.Parent;
            extension.Remove();
            if (extensions is { HasElements: false })
                extensions.Remove();
        }
    });
}
