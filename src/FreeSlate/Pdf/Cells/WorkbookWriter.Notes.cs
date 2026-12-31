using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pdf;

/// <summary>Links lead to their places in the workbook, and comments belong to the cells that they are about.</summary>
sealed partial class WorkbookWriter
{
    // What became of the pages, and what stands in the cells made of them.
    readonly ILookup<int,(CellSheet Sheet,CellPage Page)> homes;
    readonly ILookup<FlowSheet,(CellSheet Sheet,CellPiece Piece)> standing;
    readonly Dictionary<PdfPageTarget,string?> goals = [];
    // Measured: Excel repairs files with longer addresses, and those with more links on a sheet.
    const int LongestLink = 2079, MostLinks = 65530;

    // 18.3.1.47. A cell leads to one place only: the one to which most of its letters do.
    IEnumerable<(RangeRef Range,ObjectLink Goal)> Links(CellSheet sheet)
    {
        foreach (var piece in sheet.Pieces)
            if (piece.Texts.Concat(piece.Rest).SelectMany(t => t.Text.Runs.Select(r => (r.Look.Target,Length:Math.Min(t.End,r.End)-Math.Max(t.Start,r.Start)))).Where(r => r.Target != null && r.Length > 0)
                .GroupBy(r => r.Target!).MaxBy(g => g.Sum(r => r.Length))?.Key is { } target && Goal(target) is { } goal) yield return (new(piece.Row,piece.Column,piece.LastRow,piece.LastColumn),goal);
    }

    // Where a link leads: out of the workbook, or to one of its cells. None if it leads to a page that is not there.
    ObjectLink? Goal(PdfTarget target)
    {
        if (target is not PdfPageTarget { View: var view } page) return WordWriter.Address(target) is { Length:<=LongestLink } address ? new(address) : null;
        if (!goals.TryGetValue(page,out string? place)) goals[page] = place = Found();
        return place == null ? null : new(null,place);

        string? Found()
        {
            if (homes[view.Page].FirstOrDefault() is not { Sheet: { } sheet, Page: var home }) return null;
            double y = view.Rectangle?.Top ?? (view.Mode is "XYZ" or "FitH" or "FitBH" ? view.Y : null) ?? 0, x = view.Rectangle?.Left ?? (view.Mode is "XYZ" ? view.X : null) ?? 0;
            // The first text below the place. What ends to the left of it stands in another column.
            var (row,column) = (0,0);
            if (standing[home.Sheet].MinBy(p => (Foot(p.Piece)-y is var down && down > -2 ? down : 1000-down)+(p.Piece.Box.R < x-2 ? 500 : 0)) is { Piece: { } first } near) (sheet,row,column) = (near.Sheet,first.Row,first.Column);
            else (row,column) = Cell(sheet,home,x,y);
            return $"'{sheet.Name.Replace("'","''",StringComparison.Ordinal)}'!{new CellRef(row,column)}";

            // The rest of a cell stands at the top of the next page.
            double Foot(CellPiece piece) => piece.First.Sheet == home.Sheet ? piece.Foot : piece.Rest.Find(t => t.Text.Sheet == home.Sheet).Box.T;
        }
    }

    // A cell holds one comment with the answers to it. What else has been said about it follows them.
    void Discuss(Worksheet to,CellSheet sheet)
    {
        var said = new SortedDictionary<(int Row,int Column),List<PdfComment>>();
        foreach (var page in sheet.Pages)
            foreach (var remark in page.Sheet.Remarks.Where(r => r.Speaks))
            {
                if (Cell(sheet,page,remark) is not { } place) continue;
                if (!said.TryGetValue(place,out var all)) said[place] = all = [];
                all.AddRange(remark.Answers.Prepend(remark.Comment).Where(c => !string.IsNullOrWhiteSpace(c.Text)));
            }
        if (said.Count == 0) return;
        // A comment without a date is not older than the document.
        var written = PdfDocument.Moment(flow.Document.ModificationDate) ?? PdfDocument.Moment(flow.Document.CreationDate);
        var clock = book.Clock;
        try
        {
            foreach (var ((row,column),comments) in said)
            {
                CommentThread? thread = null;
                foreach (var comment in comments)
                {
                    token.ThrowIfCancellationRequested();
                    var date = ((comment.Created ?? comment.Modified)?.UtcDateTime ?? written) is { Year:>1900 } known ? known : clock?.Invoke() ?? DateTime.Now;
                    book.Clock = () => date;
                    string text = FlowRemark.Clean(comment.Text), author = FlowRemark.Clean(comment.Author).Trim() is { Length:>0 } name ? name : "Unknown";
                    if (text.Length > LongestText) text = text[..LongestText];
                    if (thread == null) thread = to.AddComment(row,column,text,author);
                    else thread.Reply(text,author);
                }
            }
        }
        finally { book.Clock = clock; }
    }

    // The cell of the words that a comment marks, or the one at its place. If nothing stands there, it is about what stands beside it.
    (int Row,int Column)? Cell(CellSheet sheet,CellPage page,FlowRemark remark)
    {
        CellPiece[] own = [.. standing[page.Sheet].Where(p => p.Sheet == sheet).Select(p => p.Piece)];
        if (remark.From is var (text,at) && Array.Find(own,p => p.Texts.Concat(p.Rest).Any(t => t.Text == text && at >= t.Start && at < t.End)) is { } marked) return (marked.Row,marked.Column);
        var bounds = remark.Comment.Bounds;
        var (x,y) = remark.Comment is PdfNote { Place: var point } ? (point.X,point.Y+6) : (bounds.Left+bounds.Width/2,bounds.Top+bounds.Height/2);
        // What is about something else on the page has no place in a table.
        if (sheet.Alone && !page.Strips.Exists(s => x > s.Room.Left && x < s.Room.Right && y > s.Room.Top && y < s.Room.Bottom)) return null;
        var (row,column) = Cell(sheet,page,x,y);
        if (sheet.Pieces.Find(p => row >= p.Row && row <= p.LastRow && column >= p.Column && column <= p.LastColumn) is { } there) return (there.Row,there.Column);
        return own.Where(p => p.First.Sheet == page.Sheet).MinBy(Way) is { } near && Way(near) < 40 ? (near.Row,near.Column) : (row,column);

        double Way(CellPiece piece) => Far(piece.Box.X,piece.Box.R,x)+3*Far(piece.Box.Y,piece.Box.T,y);
    }

    static (int Row,int Column) Cell(CellSheet sheet,CellPage page,double x,double y) =>
        page.Strips.Where(s => s.Edges.Length > 1).MinBy(s => Far(s.Room.Left,s.Room.Right,x)+3*Far(s.Edges[0],s.Edges[^1],y)) is { } strip && sheet.Columns.Length > 1
            ? (strip.First+Between(strip.Edges,y).Index,Between(sheet.Columns,sheet.Across(x-strip.Shift)).Index) : (0,0);

    static double Far(double low,double high,double at) => Math.Max(0,Math.Max(low-at,at-high));

    // The color with which most of the letters of a cell are marked.
    static uint? Marked(CellPiece piece)
    {
        var runs = piece.Texts.Concat(piece.Rest).SelectMany(t => t.Text.Runs.Select(r => (r.Look.Ground,Length:Math.Max(0,Math.Min(t.End,r.End)-Math.Max(t.Start,r.Start))))).ToArray();
        return runs.GroupBy(r => r.Ground).MaxBy(g => g.Sum(r => r.Length)) is { Key: uint and not 0xffffff and var color } most && 2*most.Sum(r => r.Length) > runs.Sum(r => r.Length) ? color : null;
    }
}
