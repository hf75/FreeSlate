using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pptx;

// Which paragraph of a slide each run of a text belongs to: what the tags of a PDF are made of (see SlideTags).
public sealed partial class TextRenderer
{
    /// <summary>
    /// The body (a:txBody and the like) whose paragraphs are drawn next, where what is drawn says which part of the slide it belongs to (see
    /// TagItem), else null.
    /// </summary>
    internal XElement? Tagged { get; set; }

    /// <summary>The marks of a paragraph's runs: its bullet or number, what it says, its links and equations.</summary>
    sealed class RunTags(List<SceneItem> items, object owner)
    {
        TagKey? open;
        int formulas;

        public void Meet(PlacedRun run) => Begin(new TagKey(owner, run.Start < 0 && !run.Ellipsis ? TagPart.Label : TagPart.Content, run.Style.Link));

        /// <summary>An equation, which is read as its characters say it.</summary>
        public void Formula(string text) => Begin(new TagKey(owner, TagPart.Formula) { Says = text, Number = ++formulas });

        void Begin(TagKey key)
        {
            if (key == open)
                return;
            End();
            items.Add(new TagItem(open = key));
        }

        public void End()
        {
            if (open != null)
                items.Add(TagItem.End);
            open = null;
        }
    }

    /// <summary>The paragraphs of the body drawn next, by their numbers among its lines.</summary>
    Func<int, List<SceneItem>, RunTags?> Tagging()
    {
        if (Tagged is not { } body)
            return (_, _) => null;
        var paragraphs = body.Elements(Ns.A + "p").ToList();
        return (paragraph, items) => new RunTags(items, paragraph >= 0 && paragraph < paragraphs.Count ? paragraphs[paragraph] : body);
    }
}
