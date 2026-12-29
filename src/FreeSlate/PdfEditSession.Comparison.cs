using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Show on the pages of one of two versions what differs, with a comment for each difference: green for what has come, red
    /// for what has gone, yellow for what is another one, violet for what stands somewhere else, and a line below text that only looks
    /// different. What a header or a footer repeats from page to page is marked once.</summary>
    /// <param name="comparison">What <see cref="PdfComparison.Of"/> has found between the document of this session and another version.</param>
    /// <param name="before">Whether this session has the old version. Otherwise it is the new one.</param>
    /// <param name="describe">What the comments say, for example in another language. Differences for which it says nothing get no comment.</param>
    /// <returns>The comments.</returns>
    public IReadOnlyList<PdfComment> MarkDifferences(PdfComparison comparison,bool before = false,Func<PdfDifference,string?>? describe = null)
    {
        ArgumentNullException.ThrowIfNull(comparison);
        var marks = new List<(int Page,PdfComment Comment)>();
        foreach (var difference in comparison.Differences)
        {
            if (difference.Repeated || (describe == null ? Said(difference,before) : describe(difference)) is not { } text) continue;
            var place = before ? difference.Before : difference.After;
            if (difference.Content == PdfComparedContent.Pages)
            {
                // What says that a page is gone stands on the one that follows it now, or on the last one.
                int number = place?.Page ?? Next(difference);
                if (number > 0) marks.Add((number,new PdfNote(new(8,8)) { Text = text,Color = Tint(difference.Kind) }));
            }
            else if (place != null)
                foreach (var comment in Marks(difference,place,before)) marks.Add((place.Page,comment with { Text = text }));
        }
        if (marks.Exists(m => m.Page < 1 || m.Page > PageCount)) throw new ArgumentException("The document does not have the pages that have been compared.",nameof(comparison));
        return Add("Mark differences",marks);

        int Next(PdfDifference difference)
        {
            var pages = comparison.Pages;
            int at = pages.TakeWhile(p => before ? p.After != difference.After!.Page : p.Before != difference.Before!.Page).Count();
            return pages.Skip(at).Concat(pages.Take(at).Reverse()).Select(p => before ? p.Before : p.After).FirstOrDefault(p => p != null) ?? 0;
        }
    }

    const uint Come = 0x7ddc8c, Gone = 0xf08080, Other = 0xffd84d, Elsewhere = 0xb9a3f0, Another = 0x2f7de1;

    static uint Tint(PdfDifferenceKind kind) => kind switch
    {
        PdfDifferenceKind.Inserted => Come, PdfDifferenceKind.Deleted => Gone, PdfDifferenceKind.Moved => Elsewhere, _ => Other
    };

    static IEnumerable<PdfComment> Marks(PdfDifference difference,PdfDifferencePlace place,bool before)
    {
        uint color = Tint(difference.Kind);
        if (place.Areas.Count == 0) yield break;
        bool missing = difference.Kind == (before ? PdfDifferenceKind.Inserted : PdfDifferenceKind.Deleted);
        switch (difference.Content)
        {
            case PdfComparedContent.Text when missing:
                // A sign below the line, where the other version has more.
                var at = place.Areas[0];
                double height = Math.Max(4,double.Hypot(at.TopLeft.X-at.BottomLeft.X,at.TopLeft.Y-at.BottomLeft.Y)), size = height*.5;
                yield return new PdfCaret(new(at.BottomLeft.X-size/2,at.BottomLeft.Y-size*.6,size,size)) { Color = before ? 0x2e9e4fu : 0xe02020u };
                break;
            case PdfComparedContent.Text: yield return new PdfTextMark(PdfTextMarkKind.Highlight,place.Areas) { Color = color }; break;
            case PdfComparedContent.Formatting: yield return new PdfTextMark(PdfTextMarkKind.Squiggly,place.Areas) { Color = Another }; break;
            default:
                foreach (var area in place.Areas)
                {
                    var box = area.Bounds;
                    yield return new PdfShape(PdfShapeKind.Rectangle,new(box.Left-2,box.Top-2,box.Width+4,box.Height+4)) { Width = 1.5,Color = Strong(color) };
                }
                break;
        }

        // A line needs more of a color than a surface behind text.
        static uint Strong(uint color) => color switch { Come => 0x2e9e4f, Gone => 0xe02020, Elsewhere => 0x7a4fd0, _ => 0xe0a000 };
    }

    static string Said(PdfDifference difference,bool before)
    {
        var (own,other) = before ? (difference.Before,difference.After) : (difference.After,difference.Before);
        string what = difference.Content switch
        {
            PdfComparedContent.Pages => "Page", PdfComparedContent.Formatting => "Format", PdfComparedContent.Pictures => "Picture", PdfComparedContent.Drawings => "Drawing", PdfComparedContent.Links => "Link",
            PdfComparedContent.Comments => "Comment", PdfComparedContent.Fields => "Field", _ => "Text"
        }, more = "";
        if (difference.Content == PdfComparedContent.Formatting) more = ": "+Look(other?.Format);
        else if (difference.Kind == PdfDifferenceKind.Moved) more = $" {(before ? "to" : "from")} page {other?.Page}";
        else if (difference.Kind is PdfDifferenceKind.Changed or PdfDifferenceKind.Deleted && !before || difference.Kind is PdfDifferenceKind.Changed or PdfDifferenceKind.Inserted && before)
            more = difference.Content == PdfComparedContent.Pages ? $" ({other?.Page})" : other?.Text is { Length:>0 } text ? ": "+text : "";
        return what+" "+difference.Kind switch
        {
            PdfDifferenceKind.Inserted => "inserted", PdfDifferenceKind.Deleted => "deleted", PdfDifferenceKind.Moved => "moved", _ => before ? "changed to" : "changed, was"
        }+more switch { "" when difference.Kind == PdfDifferenceKind.Changed => " another one", _ => more };

        static string Look(PdfTextFormat? format)
        {
            if (format == null) return "";
            var said = new List<string> { format.Font,format.Size.ToString("0.##",CultureInfo.InvariantCulture)+" pt" };
            if (format.Bold) said.Add("bold");
            if (format.Italic) said.Add("italic");
            if (format.Underline) said.Add("underlined");
            if (format.StrikeOut) said.Add("struck out");
            if (format.Color != 0) said.Add("#"+format.Color.ToString("x6",CultureInfo.InvariantCulture));
            return string.Join(", ",said);
        }
    }
}
