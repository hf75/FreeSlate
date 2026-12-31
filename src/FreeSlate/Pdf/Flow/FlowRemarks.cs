using Letter = FreeSlate.Pdf.PageReading.Letter;

namespace FreeSlate.Pdf;

/// <summary>17.13.4. A comment on a page, and what has been answered to it.</summary>
sealed class FlowRemark(PdfComment comment)
{
    internal readonly PdfComment Comment = comment;
    internal readonly List<PdfComment> Answers = [];
    /// <summary>The words it is about.</summary>
    internal (FlowText Text,int At)? From, To;
    /// <summary>What it belongs to on a page without such words.</summary>
    internal FlowItem? Home;
    /// <summary>Its number in the new document. Its answers have the next ones.</summary>
    internal int Number;

    /// <summary>Whether it says something. A mark without words is only a mark.</summary>
    internal bool Speaks => Answers.Count != 0 || !string.IsNullOrWhiteSpace(Comment.Text) && Comment is not PdfTextBox;

    internal bool Covers(double x,double y)
    {
        if (Comment is not PdfTextMark { Areas: var areas }) return false;
        foreach (var area in areas)
            if (area.Bounds is var b && x >= b.Left && x <= b.Left+b.Width && y >= b.Top && y <= b.Top+b.Height) return true;
        return false;
    }

    /// <summary>What letters look like that it marks.</summary>
    internal FlowLook Dress(FlowLook look) => Comment is not PdfTextMark mark ? look : mark.Kind switch
    {
        PdfTextMarkKind.Highlight => look with { Ground = Paper(mark.Color ?? 0xffff00,mark.Opacity) },
        PdfTextMarkKind.StrikeOut => look with { Through = true },
        _ => look with { Below = true }
    };

    /// <summary>XML 1.0, 2.2. A text without what cannot be written.</summary>
    internal static string Clean(string text) => string.Concat(text.ReplaceLineEndings("\n").Where(c => c is '\n' or '\t' or >= ' ' and not ('\ufffe' or '\uffff')));

    static uint Paper(uint color,double share)
    {
        uint result = 0;
        for (int shift = 16; shift >= 0; shift -= 8) result |= (uint)Math.Round(255-(255-(color >> shift & 255))*Math.Clamp(share,0,1)) << shift;
        return result;
    }
}

sealed partial class FlowDocument
{
    /// <summary>The comments in the order of the text.</summary>
    internal readonly List<FlowRemark> Remarks = [];

    // Which words the comments are about. One that marks none belongs to the word next to it. Word loses those in boxes, in notes, in headers and in footers.
    void FindRemarks()
    {
        if (!Sheets.Exists(s => s.Remarks.Exists(r => r.Speaks))) return;
        var order = new Dictionary<object,int>(ReferenceEqualityComparer.Instance);
        foreach (var section in Sections) Count(section.Items);
        if (order.Count == 0) return;
        FlowText[] texts = [.. order.Keys.OfType<FlowText>()];
        foreach (var (sheet,own) in Sheets.SelectMany(s => s.Remarks.Where(r => r.Speaks).Select(r => (s,r))))
        {
            if (own.From is not var (first,_) || own.To is not var (last,_) || !order.TryGetValue(first,out int a) || !order.TryGetValue(last,out int b)) Next(sheet,own);
            else if (b < a) own.To = (first,first.Text.Length);
            Remarks.Add(own);
        }
        int number = 0;
        Remarks.Sort((a,b) => Place(a).CompareTo(Place(b)));
        foreach (var remark in Remarks)
        {
            remark.Number = number;
            number += 1+remark.Answers.Count;
        }

        (int,int) Place(FlowRemark remark) => remark.From is var (text,at) ? (order[text],at) : (order[remark.Home!],0);

        void Count(List<FlowItem> items)
        {
            foreach (var item in items)
                if (item is FlowPassage passage)
                    foreach (var piece in passage.Pieces) order.TryAdd(piece.Text,order.Count);
                else if (item is FlowTable table)
                    foreach (var cell in table.Cells) Count(cell.Items);
                else order.TryAdd(item,order.Count);
        }

        void Next(FlowSheet sheet,FlowRemark remark)
        {
            // The sign that leads to the note.
            if (remark.From is var (there,_) && Notes.Find(n => Within(n.Items).Any(p => p.Pieces.Exists(i => i.Text == there))) is { } note)
                foreach (var text in texts)
                    foreach (var (from,to,other,own) in text.Notes)
                        if (other == note && !own)
                        {
                            (remark.From,remark.To) = ((text,from),(text,to));
                            return;
                        }
            // On a page whose texts all stand in boxes it belongs to what holds these.
            if (!Array.Exists(texts,t => t.Sheet == sheet))
            {
                var items = order.Keys.OfType<FlowItem>().ToArray();
                if ((Array.Find(items,i => i.Sheet == sheet) ?? (texts.Length == 0 ? items[0] : null)) is { } holder)
                {
                    (remark.From,remark.To,remark.Home) = (null,null,holder);
                    return;
                }
            }
            var bounds = remark.Comment.Bounds;
            var (x,y) = remark.Comment is PdfNote { Place: var point } ? (point.X,point.Y+6) : (bounds.Left+bounds.Width/2,bounds.Top+bounds.Height/2);
            // On a page without a text it is that of a page before it.
            int at = Sheets.IndexOf(sheet);
            var place = sheet;
            while (!Array.Exists(texts,t => t.Sheet == place) && at > 0) place = Sheets[--at];
            var home = texts.Where(t => t.Sheet == place).DefaultIfEmpty(texts[0]).MinBy(t => Far(t.Box.X,t.Box.R,x)+3*Far(t.Box.Y,t.Box.T,y))!;
            var (start,end) = (0,home.Text.Length);
            if (home.Places.Count != 0 && home.Sheet == sheet)
            {
                (_,start,end) = home.Places.MinBy(p => p.Letter.Line.At((p.Letter.From+p.Letter.To)/2,p.Letter.Line.Level) is var (a,b) ? Math.Abs(a-x)+3*Math.Abs(b-y) : 0);
                while (start > 0 && !char.IsWhiteSpace(home.Text[start-1])) start--;
                while (end < home.Text.Length && !char.IsWhiteSpace(home.Text[end])) end++;
            }
            (remark.From,remark.To) = ((home,start),(home,end));
        }

        static double Far(double low,double high,double at) => Math.Max(0,Math.Max(low-at,at-high));
    }
}
