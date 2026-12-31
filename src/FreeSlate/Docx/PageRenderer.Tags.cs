using System.Xml.Linq;
using FreeSlate.Docx.Layout;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Docx;

// Which part of the document each piece of a page belongs to: what the tags of a PDF are made of (see DocumentTags).
public sealed partial class PageRenderer
{
    /// <summary>What knows the structure of the document, where its pages are to say which parts of it they draw (see TagItem), else null.</summary>
    internal ITagSource? Tagged { get; init; }

    /// <summary>Whether what is drawn is a header's or a footer's, which decorates the page.</summary>
    bool decorating;

    /// <summary>The marks of a line's pieces: the paragraph's text, its number, what leads somewhere, an equation.</summary>
    sealed class LineTags(List<SceneItem> items, ParagraphBlock paragraph, Leads leads, IReadOnlyDictionary<object, string> tips)
    {
        readonly List<(string Target, TagKey Key)> links = [];
        int formulas;

        /// <summary>The part the pieces drawn last belong to, or null before the first.</summary>
        public TagKey? Open { get; private set; }

        public void Meet(Piece piece)
        {
            if (piece.Equation != null)
                return;
            // A note separator and the dots a tab leads with say nothing. A heading's number is part of what it says (measured in Word's PDF).
            if (piece.Separator || piece.Leader != null)
                Begin(TagKey.Decoration);
            else if (piece.IsLabel)
                Begin(new TagKey(paragraph.Element, paragraph.Format.OutlineLevel is >= 0 and < 9 ? TagPart.Content : TagPart.Label));
            else if (!piece.IsTab)
            {
                var link = leads.TargetOf(piece) is { } target ? Link(target, tips) : null;
                Begin(new TagKey(paragraph.Element, TagPart.Content, link));
                if (link != null && (links.Count == 0 || links[^1].Key != Open))
                    links.Add((link.Href!, Open!));
            }
        }

        /// <summary>An equation, which is read as its characters say it.</summary>
        public void Formula(string text) => Begin(new TagKey(paragraph.Element, TagPart.Formula) { Says = text, Number = ++formulas });

        void Begin(TagKey key)
        {
            if (key == Open)
                return;
            End();
            items.Add(new TagItem(Open = key));
        }

        public void End()
        {
            if (Open != null)
                items.Add(TagItem.End);
            Open = null;
        }

        /// <summary>The part of the document an area that leads somewhere belongs to: the pieces that lead there too, in their order.</summary>
        public TagKey KeyOf(TextLink link)
        {
            if (links.FindIndex(l => l.Target == link.Href) is >= 0 and var at)
            {
                var key = links[at].Key;
                if (links.Count(l => l.Target == link.Href) > 1)
                    links.RemoveAt(at);
                return key;
            }
            return new TagKey(paragraph.Element, TagPart.Content, link);
        }
    }

    static TextLink Link(string target, IReadOnlyDictionary<object, string> tips) => new(target, null, tips.GetValueOrDefault(target));

    LineTags? TagsOf(PlacedLine line, List<SceneItem> items, Leads leads) =>
        Tagged == null || decorating || line.Story || line.Repeated || line.Line.Paragraph is not { } paragraph ? null : new LineTags(items, paragraph, leads, context.LinkTips);

    /// <summary>
    /// The items of a drawing without its text, said to be the drawing's. A shape with text and no description only frames the text, and
    /// what its author has marked as decorative is that (measured in Word's PDF, which has no element for either).
    /// </summary>
    List<SceneItem> Said(PlacedDrawing drawing, List<SceneItem> drawn)
    {
        if (Tagged == null || drawn.Count == 0)
            return drawn;
        // The parts of a diagram can be read only as long as the document is open.
        var key = decorating ? TagKey.Decoration : drawing.Tag ?? (DocumentTags.Decorates(drawing) ? TagKey.Decoration
            : new TagKey(drawing.Drawing) { Says = DocumentTags.Description(drawing.Drawing) ?? DocumentTags.Letters(drawing.Drawing) ?? DiagramWords.Of(drawing.Drawing, context.Package, drawing.Part, context.Load) });
        return [new TagItem(key) { Area = (drawing.X * PxPerPt, drawing.Y * PxPerPt, drawing.Width * PxPerPt, drawing.Height * PxPerPt) }, .. drawn, TagItem.End];
    }
}
