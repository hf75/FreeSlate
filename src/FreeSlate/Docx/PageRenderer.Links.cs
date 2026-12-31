using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx.Layout;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Docx;

// What a PDF of the pages has beside the drawing: where its links stand and lead to, and the headings its bookmarks show.
public sealed partial class PageRenderer
{
    /// <summary>
    /// The parts of a line that lead somewhere, gathered piece by piece: neighbours with one target are one part, with the tabs
    /// between them (a line of contents, whose page number leads there too). Word's PDF has them so, each as high as its line.
    /// </summary>
    /// <param name="references">Where the notes' marks and the fields of the line's paragraph lead that refer to another place, by their offsets in its text.</param>
    sealed class Leads(Dictionary<int, string>? references, SourceMap? sources)
    {
        List<(string Target, double From, double To, string Text)>? parts;

        /// <summary>Whether nothing but tabs has followed the last part.</summary>
        bool open;

        public void Add(Piece piece, double x)
        {
            if (piece.Link is { Length: > 0 } link)
                Lead(link, x, x + piece.Width, piece.Text);
            else if (references == null || sources == null || piece.Start < 0 || piece.IsTab)
                open &= piece.IsTab;
            else
                Within(piece, x, piece.Width);
        }

        /// <summary>Where all of a piece leads, or null.</summary>
        public string? TargetOf(Piece piece)
        {
            if (piece.Link is { Length: > 0 } link)
                return link;
            if (references == null || sources == null || piece.Start < 0 || piece.Text.Length == 0)
                return null;
            var target = At(piece.Start);
            for (var i = 1; i < piece.Text.Length && target != null; i++)
            {
                if (At(piece.Start + i) != target)
                    return null;
            }
            return target;

            string? At(int index) => index < sources.Count ? references.GetValueOrDefault(sources[index]) : null;
        }

        /// <summary>What refers to another place in a piece: a note's mark or a field's result that looks like the text beside it is one piece with it.</summary>
        void Within(Piece piece, double x, double width)
        {
            var (target, from, at, spaces, begins) = ((string?)null, 0.0, 0.0, 0, 0);
            for (var i = 0; i <= piece.Text.Length; i++)
            {
                var index = piece.Start + i;
                var next = i < piece.Text.Length && index < sources!.Count ? references!.GetValueOrDefault(sources[index]) : null;
                if (i == piece.Text.Length || i > 0 && next != target)
                {
                    if (target == null)
                        open = false;
                    else
                        Lead(target, x + (piece.RightToLeft ? width - at : from), x + (piece.RightToLeft ? width - from : at), piece.Text[begins..i]);
                    (from, begins) = (at, i);
                }
                target = next;
                if (i < piece.Text.Length)
                    at += piece.Advances[i] + (piece.Widened(i, ref spaces) ? piece.SpaceExtra : 0);
            }
        }

        void Lead(string target, double from, double to, string text)
        {
            if (open && parts![^1] is var last && last.Target == target)
                parts[^1] = (target, Math.Min(last.From, from), Math.Max(last.To, to), last.Text + text);
            else
                (parts ??= []).Add((target, from, to, text));
            open = true;
        }

        public void Write(List<SceneItem> items, double top, double height, IReadOnlyDictionary<object, string> tips, LineTags? tags)
        {
            foreach (var (target, from, to, text) in parts ?? [])
            {
                var link = Link(target, tips);
                if (tags != null)
                    items.Add(new TagItem(tags.KeyOf(link)));
                items.Add(new LinkAreaItem(link, from * PxPerPt, top * PxPerPt, (to - from) * PxPerPt, height * PxPerPt) { Says = text });
                if (tags != null)
                    items.Add(TagItem.End);
            }
        }
    }

    (ParagraphBlock Of, Dictionary<int, string>? Targets)? referring;

    /// <summary>
    /// Where the marks of notes in a paragraph lead, the drawings in its hyperlinks, and its fields that refer to a bookmark and ask for
    /// a link (\h): Word's PDF has links there (measured with REF and PAGEREF, which have none without the switch; no note leads back
    /// to its mark).
    /// </summary>
    Dictionary<int, string>? References(ParagraphBlock paragraph)
    {
        if (referring is { } known && ReferenceEquals(known.Of, paragraph))
            return known.Targets;
        Dictionary<int, string>? targets = null;
        (XElement? Run, string Place) marked = default;
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            if (inline is FieldInline { Type: "REF" or "PAGEREF" or "NOTEREF" } field
                && FieldEvaluator.Words(field.Instruction) is [_, var name, .. var switches] && switches.Contains("\\h", StringComparer.OrdinalIgnoreCase))
                (targets ??= [])[at] = "#" + name;
            else if (inline is NoteReferenceInline { Own: false } note)
            {
                marked = (note.Mark.Length == 0 ? note.Xml?.Parent : null, "#" + NotePlace(note.Endnote, note.Id));
                (targets ??= [])[at] = marked.Place;
            }
            else if (inline is DrawingInline { Link: { Length: > 0 } linked })
                (targets ??= [])[at] = linked;
            // A mark of its own (w:customMarkFollows) is the rest of the run.
            else if (marked is { Run: not null, Place: { } place } && inline.Xml?.Parent == marked.Run)
            {
                for (var i = 0; i < ParagraphText.Length(inline); i++)
                    targets![at + i] = place;
            }
            at += ParagraphText.Length(inline);
        }
        referring = (paragraph, targets);
        return targets;
    }

    /// <summary>The name of the place where a note begins, which no bookmark can have.</summary>
    internal static string NotePlace(bool endnote, string id) => $"\0{(endnote ? "endnote" : "footnote")} {id}";

    /// <summary>
    /// The headings that begin on a page and the places of its notes and of the bookmarks in its text, in tables too. As in Word's PDF
    /// the headings are the paragraphs with an outline level that say something and stand in no table (measured with Word 16).
    /// </summary>
    void Navigation(PageBox page, PageScene scene)
    {
        (double X, double Y) At(double x, double y) => page.Upright != null ? (page.PaperWidth - y, x) : (x, y);
        var begun = new HashSet<ParagraphBlock>(ReferenceEqualityComparer.Instance);
        var found = new HashSet<string>(StringComparer.Ordinal);
        foreach (var placed in page.Lines)
        {
            if (placed.Line.Paragraph is not { } paragraph)
                continue;
            if (placed.Line.First && !placed.Story && paragraph.Format.OutlineLevel is >= 0 and < 9 and var level && Title(paragraph) is { Length: > 0 } title
                && !paragraph.Element.Ancestors().Any(a => a.Name == Wml.W + "tc"))
            {
                var (x, y) = At(placed.Left, placed.Top);
                scene.Outline.Add(new OutlineEntry(title, level + 1, x, y));
            }
            foreach (var name in Bookmarks(placed.Line, paragraph, begun))
            {
                var (x, y) = At(placed.Left, placed.Top);
                if (found.Add(name))
                    scene.Places.Add(new BookmarkItem(name, x, y));
            }
            if (placed.Line.First && paragraph.Element.Ancestors().FirstOrDefault(a => a.Name.LocalName is "footnote" or "endnote" && a.Name.Namespace == Wml.W) is { } note
                && note.Attr("id") is { } id && NotePlace(note.Name.LocalName == "endnote", id) is var mark && found.Add(mark))
            {
                var (x, y) = At(placed.Left, placed.Top);
                scene.Places.Add(new BookmarkItem(mark, x, y));
            }
        }
    }

    /// <summary>The bookmarks that begin on a line of a paragraph; of several lines with one, the first is meant.</summary>
    /// <param name="begun">The paragraphs met before, this one from now on too: its lines may go on on another page.</param>
    static IEnumerable<string> Bookmarks(Line line, ParagraphBlock paragraph, HashSet<ParagraphBlock> begun)
    {
        if (!paragraph.Content.Exists(i => i is BookmarkInline or FieldInline { Cached.Count: > 0 }))
            yield break;
        var (goesOn, from, to) = (!begun.Add(paragraph), int.MaxValue, -1);
        foreach (var piece in line.Pieces)
        {
            for (var i = 0; line.Sources is { } sources && piece.Start >= 0 && i < piece.Text.Length && piece.Start + i < sources.Count; i++)
            {
                if (sources[piece.Start + i] is >= 0 and var offset)
                    (from, to) = (Math.Min(from, offset), Math.Max(to, offset + 1));
            }
        }
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            // A bookmark in what shows nothing, or behind all of it, belongs to the line before it.
            if ((at < to || line.Last) && (at >= from || line.First || goesOn))
            {
                foreach (var name in Names(inline))
                    yield return name;
            }
            at += ParagraphText.Length(inline);
        }

        // Word's own lists of figures lead into the result of the field that counts them.
        static IEnumerable<string> Names(Inline inline) => inline switch
        {
            BookmarkInline bookmark => [bookmark.Name],
            FieldInline field => field.Cached.SelectMany(Names),
            _ => [],
        };
    }

    /// <summary>What a heading says in the outline: its number and its text in one line, with what its fields show.</summary>
    string Title(ParagraphBlock paragraph)
    {
        var text = new StringBuilder();
        if (paragraph.Label?.Text is { } label && label.Any(char.IsLetterOrDigit))
            text.Append(label).Append(' ');
        Write(paragraph.Content);
        for (var i = 0; i < text.Length; i++)
        {
            if (char.IsWhiteSpace(text[i]) || char.IsControl(text[i]))
                text[i] = ' ';
        }
        return string.Join(' ', text.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries));

        void Write(List<Inline> inlines)
        {
            foreach (var inline in inlines)
            {
                if (inline.Format.Vanish == true)
                    continue;
                switch (inline)
                {
                    case TextInline t:
                        text.Append(t.Text.Replace("\u00AD", "", StringComparison.Ordinal));
                        break;
                    case TabInline or BreakInline:
                        text.Append(' ');
                        break;
                    case FieldInline field when layout?.Evaluator?.Value(field, null) is { } value:
                        text.Append(value);
                        break;
                    case FieldInline field:
                        Write(field.Cached);
                        break;
                }
            }
        }
    }
}
