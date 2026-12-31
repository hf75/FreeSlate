using FreeSlate.Text;

namespace FreeSlate.Rendering;

/// <summary>Which part of a paragraph something drawn is (see TagKey).</summary>
enum TagPart : byte
{
    /// <summary>What it says or shows.</summary>
    Content,

    /// <summary>The number or the bullet before it.</summary>
    Label,

    /// <summary>An equation in it.</summary>
    Formula,
}

/// <summary>
/// The part of the document something drawn belongs to: what it was read from (a paragraph's or a drawing's element, a cell), whether it
/// is its label, and the link it stands in. Without an owner it only decorates the page (borders, a header, what the master shows) and
/// nobody reads it aloud.
/// </summary>
sealed record TagKey(object? Owner, TagPart Part = TagPart.Content, TextLink? Link = null)
{
    /// <summary>What an equation or a drawing is read as.</summary>
    public string? Says { get; init; }

    /// <summary>Which equation of its paragraph it is; for a cell 1 for what flows into a page from one beside it.</summary>
    public int Number { get; init; }

    /// <summary>What decorates a page.</summary>
    public static readonly TagKey Decoration = new((object?)null);
}

/// <summary>
/// What follows among a scene's items belongs to a part of the document, until the item without a key that ends it; where one stands
/// within another, the inner one counts. It draws nothing: the tags of a PDF are made of it (see ITagSource).
/// </summary>
sealed record TagItem(TagKey? Key) : LeadItem
{
    /// <summary>Ends what the last item with a key began.</summary>
    public static readonly TagItem End = new((TagKey?)null);

    /// <summary>The area of a picture or a drawing, in the units of what it stands in: pixels (<see cref="LinkAreaItem"/>).</summary>
    public (double X, double Y, double Width, double Height)? Area { get; init; }

    /// <summary>Items that belong to an owner, or decorate the page where there is none; nothing where there are none.</summary>
    public static List<SceneItem> Around(object? owner, List<SceneItem> items) =>
        items.Count == 0 ? items : [new TagItem(owner == null ? TagKey.Decoration : new TagKey(owner)), .. items, End];
}

/// <summary>A piece of a page's drawing that belongs to one part of the document: marked content (ISO 32000, 14.6), by its page and its number there.</summary>
sealed class TagContent(int page, int number, TagKey key)
{
    public int Page => page;
    public int Number => number;
    public TagKey Key => key;
}

/// <summary>
/// An element of a document's structure (ISO 32000, 14.7): its role, one of the standard ones, and in reading order what it holds, other
/// elements and pieces of the pages.
/// </summary>
sealed class TagNode(string role)
{
    public string Role { get; set; } = role;

    /// <summary>The elements (TagNode) and pieces of pages (TagContent) it holds.</summary>
    public List<object> Kids { get; } = [];

    /// <summary>What it is read as where it has no words of its own: a picture's description, what an equation says.</summary>
    public string? Alternative { get; set; }

    /// <summary>The text it shows by shapes in place of letters: WordArt.</summary>
    public string? Actual { get; set; }

    public string? Language { get; set; }

    /// <summary>A name for it, which readers show in the list of what a document consists of.</summary>
    public string? Title { get; set; }

    /// <summary>What it was made of: the links of a drawing and its area belong to the element that has the drawing for its owner.</summary>
    public object? Owner { get; set; }

    /// <summary>The page all of it is on, where it stands for one: a slide.</summary>
    public int? Page { get; set; }

    /// <summary>For a cell the columns and rows it takes, for a head what it is the head of: Column, Row or Both.</summary>
    public int ColumnSpan { get; set; } = 1;
    public int RowSpan { get; set; } = 1;
    public string? Scope { get; set; }

    /// <summary>What a table is about.</summary>
    public string? Summary { get; set; }

    /// <summary>For a list how it is numbered: Decimal, UpperRoman, LowerRoman, UpperAlpha, LowerAlpha, Disc, Circle, Square or None.</summary>
    public string? Numbering { get; set; }

    public TagNode With(params object?[] kids)
    {
        foreach (var kid in kids)
        {
            if (kid is IEnumerable<object> several)
                Kids.AddRange(several);
            else if (kid != null)
                Kids.Add(kid);
        }
        return this;
    }

    /// <summary>The pieces of a paragraph as an element holds them: those of one link that follow each other in an element of their own, as equations are.</summary>
    public static List<object> Pieces(IEnumerable<TagContent> pieces)
    {
        var kids = new List<object>();
        TextLink? before = null;
        foreach (var piece in pieces)
        {
            if (piece.Key.Part == TagPart.Formula)
            {
                if (kids.Count > 0 && kids[^1] is TagNode { Role: "Formula" } same && ((TagContent)same.Kids[0]).Key == piece.Key)
                    same.Kids.Add(piece);
                else
                    kids.Add(new TagNode("Formula") { Alternative = piece.Key.Says }.With(piece));
            }
            else if (piece.Key.Link is not { } link)
                kids.Add(piece);
            else if (link == before && kids[^1] is TagNode open)
                open.Kids.Add(piece);
            else
                kids.Add(new TagNode("Link").With(piece));
            before = piece.Key.Link;
        }
        return kids;
    }
}

/// <summary>What the pages of a document have drawn, by what it belongs to.</summary>
sealed class DrawnTags
{
    readonly Dictionary<object, List<TagContent>> pieces = [];
    readonly HashSet<object> taken = [];

    public void Add(TagContent piece)
    {
        if (piece.Key.Owner is not { } owner)
            return;
        if (!pieces.TryGetValue(owner, out var list))
            pieces[owner] = list = [];
        list.Add(piece);
    }

    /// <summary>What the pieces belong to.</summary>
    public IEnumerable<object> Owners => pieces.Keys;

    /// <summary>The pieces that belong to an owner, in the order they were drawn; nothing the second time.</summary>
    public IReadOnlyList<TagContent> Take(object owner) => pieces.TryGetValue(owner, out var list) && taken.Add(owner) ? list : [];

    /// <summary>What nobody has asked for, by its owner.</summary>
    public IEnumerable<(object Owner, IReadOnlyList<TagContent> Pieces)> Rest() =>
        pieces.Where(p => !taken.Contains(p.Key)).Select(p => (p.Key, (IReadOnlyList<TagContent>)p.Value));
}

/// <summary>Where the structure of a document comes from whose pages say what they draw (see TagItem).</summary>
interface ITagSource
{
    /// <summary>The language of the document (a tag of RFC 3066), or null where nothing says it.</summary>
    string? Language { get; }

    /// <summary>The elements at the top of the document's structure, in reading order, for what its pages have drawn.</summary>
    IEnumerable<TagNode> Structure(DrawnTags drawn);
}

/// <summary>
/// Paragraphs that follow each other as a structure holds them: those with labels as the items of lists, nested by their levels, as in
/// the PDF files of Office.
/// </summary>
sealed class TagFlow(List<object> into)
{
    readonly List<(int Level, object? List, TagNode Element, TagNode Body)> open = [];

    /// <summary>Something that is no item of a list, which ends those before it.</summary>
    public void Add(TagNode node)
    {
        open.Clear();
        into.Add(node);
    }

    /// <summary>What stands beside the last one: in its item where that is one, so that the list goes on behind it.</summary>
    public void Beside(TagNode node) => (open.Count > 0 ? open[^1].Body.Kids : into).Add(node);

    /// <summary>An item of a list.</summary>
    /// <param name="level">Its level, from 0.</param>
    /// <param name="list">What the items of one list have in common.</param>
    /// <param name="numbering">How its level is numbered (see TagNode.Numbering).</param>
    /// <param name="label">The pieces its label is drawn with.</param>
    /// <param name="content">What it says.</param>
    public TagNode Item(int level, object? list, string numbering, IEnumerable<object> label, IEnumerable<object> content)
    {
        while (open.Count > 0 && (open[^1].Level > level || open[^1].Level == level && !Equals(open[^1].List, list)))
            open.RemoveAt(open.Count - 1);
        TagNode element;
        if (open.Count > 0 && open[^1].Level == level)
        {
            element = open[^1].Element;
            open.RemoveAt(open.Count - 1);
        }
        else
        {
            element = new TagNode("L") { Numbering = numbering };
            (open.Count > 0 ? open[^1].Body.Kids : into).Add(element);
        }
        var body = new TagNode("LBody").With(content);
        var item = new TagNode("LI");
        var before = new TagNode("Lbl").With(label);
        if (before.Kids.Count > 0)
            item.Kids.Add(before);
        item.Kids.Add(body);
        element.Kids.Add(item);
        open.Add((level, list, element, body));
        return body;
    }
}
