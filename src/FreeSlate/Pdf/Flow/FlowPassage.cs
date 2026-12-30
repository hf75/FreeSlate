namespace FreeSlate.Pdf;

/// <summary>Something that follows something else in the new document: a paragraph, a table or a figure.</summary>
abstract class FlowItem
{
    /// <summary>The page on which it begins.</summary>
    internal abstract FlowSheet Sheet { get; }
    /// <summary>What it fills on this page, and the last page it has something on.</summary>
    internal (double X,double Y,double R,double T) Box;
    internal FlowSheet LastSheet = null!;
    /// <summary>In which column of its section it begins and ends.</summary>
    internal int Column, LastColumn;
    /// <summary>The edges between which it is set, from the left of the page.</summary>
    internal (double Left,double Right) Room;
    /// <summary>Where a program that sets text would let its first line begin and its last one end.</summary>
    internal double Top, Bottom;
    /// <summary>The space it asks for above and below. Of two that meet the larger one counts.</summary>
    internal double Before, After;
    /// <summary>What begins with it although there would have been room for it before.</summary>
    internal FlowBreak Breaks;
    /// <summary>Whether the page breaks before it by a sign of its own, so that the space above it stays.</summary>
    internal bool Opens;
    /// <summary>What has a place of its own beside, behind or in front of the text and moves with it.</summary>
    internal readonly List<FlowFigure> Figures = [];
    /// <summary>Where its own space begins: at the end of what is above it.</summary>
    internal double Origin;
}

enum FlowBreak { None, Column, Page }

/// <param name="At">From the left edge of the page.</param>
/// <param name="Kind">Whether the text begins there, ends there or has its middle there.</param>
readonly record struct FlowStop(double At,PdfTextAlignment Kind,char? Leader);

/// <summary>A paragraph of the new document. It can consist of parts that stood on several pages, or beside each other.</summary>
sealed class FlowPassage : FlowItem
{
    /// <param name="Tab">Whether it stands behind a tab.</param>
    internal readonly record struct Piece(FlowText Text,int Start,int End,bool Tab)
    {
        /// <summary>Whether it ends within a word, without the hyphen that stood there.</summary>
        internal bool Divided => End > 0 && End < Text.Text.Length;
        /// <summary>Whether the text of the next one goes on without a space.</summary>
        internal bool Tight { get; init; }
        /// <summary>What stands between it and the next one, if that has no tab.</summary>
        internal string Joint => Divided ? "\u00ad" : Tight || End == 0 || char.IsWhiteSpace(Text.Text[End-1]) ? "" : " ";
    }

    internal readonly List<Piece> Pieces = [];
    internal readonly List<FlowStop> Stops = [];
    /// <summary>The text with its first line, and the one with its last line.</summary>
    internal FlowText First => Pieces[0].Text;
    internal FlowText Last => Pieces[^1].Text;
    /// <summary>The one that tells where its lines begin and end.</summary>
    internal FlowText Main => Pieces.Count > 1 && Pieces[1].Tab && Pieces[1].Text.Rows > 1 ? Pieces[1].Text : First;
    internal override FlowSheet Sheet => First.Sheet;

    /// <summary>The look of most of its letters.</summary>
    internal FlowLook Look = null!;
    internal FlowStyle Style = null!;
    internal PdfTextAlignment Alignment;
    /// <summary>Whether others tell how it is aligned.</summary>
    internal bool Settled;
    /// <summary>From the edges of the text to its lines, and from there to the beginning of the first one. Where text is read from the right, the left edge is the right one.</summary>
    internal double Left, Right, Indent;
    /// <summary>The distance of its lines as a multiple of what the font wants, or in points.</summary>
    internal double? Factor, Exact;
    /// <summary>How far its lines are from each other, if it has several.</summary>
    internal double Step = double.NaN;
    /// <summary>Whether it begins an entry of a list, and on which level of it. Then the list says what stands before its text.</summary>
    internal (FlowList List,int Level)? Entry;
    internal bool Backwards => First.Backwards;
    /// <summary>The empty lines before it, and how high each is.</summary>
    internal (int Count,double Step) Blanks;
    /// <summary>17.3.1.44. Whether a single line of it can stand at the end of a page, although that is not so elsewhere.</summary>
    internal bool Loose;
    /// <summary>Whether a page or a column ends with it although its style keeps it together with what follows.</summary>
    internal bool Parts;
    internal FlowFrame? Frame;
    /// <summary>The lines on its left, above, on its right and below it.</summary>
    internal FlowSide?[]? Sides;

    internal FlowPassage(FlowText text)
    {
        Pieces.Add(new(text,0,text.Text.Length,false));
        (Look,Alignment,Box,LastSheet) = (text.Look,text.Source.Alignment,text.Box,text.Sheet);
        Stops.AddRange(text.Stops.Select(s => new FlowStop(s,PdfTextAlignment.Left,null)).DistinctBy(s => Math.Round(s.At)).OrderBy(s => s.At));
        // What stands behind dots at the end of the line.
        if (text.Leader is { } leader) Stops.Add(new(text.Backwards ? text.Source.Lines[^1].From : text.Source.Lines[^1].To,PdfTextAlignment.Right,leader));
    }

    /// <summary>A text on another page, or in another column, that goes on with it.</summary>
    internal void Continue(FlowPassage next)
    {
        var (last,source,line) = (Pieces[^1],Pieces[^1].Text.Source,next.First.Source.Lines[0]);
        if (last.End == last.Text.Text.Length && last.Text.Sheet.Reading.Fold(source,source.Lines[^1],line,next.First.Sheet.Reading) != null && last.Text.Text[^1] is '-' or '\u2010') Pieces[^1] = last with { End = last.End-1 };
        else if (PageReading.Joined(source.Lines[^1],line)) Pieces[^1] = last with { Tight = true };
        Pieces.AddRange(next.Pieces);
        (LastSheet,LastColumn) = (next.LastSheet,next.LastColumn);
    }

    /// <summary>The bullet or the number before a text.</summary>
    /// <param name="From">Where it begins and ends, and where the text behind it begins, from the edge at which the lines begin.</param>
    internal readonly record struct Sign(string Text,double From,double To,double Body,FlowLook Look);

    internal Sign? Label
    {
        get
        {
            bool back = Backwards;
            double Begin((double X,double Y,double R,double T) box) => back ? Room.Right-box.R : box.X-Room.Left;
            // It stands there as a text of its own if there is much room behind it.
            if (Pieces.Count > 1 && Pieces[1].Tab && First is { Rows:1, Label:null, Runs.Count:>0, Insets.Count:0 } sign && sign.Text.Length < 13 && Stops.Count < 2)
                return new(sign.Text.Trim(),Begin(sign.Box),Begin(sign.Box)+sign.Box.R-sign.Box.X,Pieces[1].Text.Source.Lines[0] is var line && back ? Room.Right-line.To : line.From-Room.Left,sign.Runs[0].Look);
            if (First.Label is not var (end,_,from,to,body)) return null;
            return back ? new(First.Text[..end].Trim(),Room.Right-from,Room.Right-to,Room.Right-body,First.Runs[0].Look) : new(First.Text[..end].Trim(),from-Room.Left,to-Room.Left,body-Room.Left,First.Runs[0].Look);
        }
    }

    internal string Text => string.Concat(Pieces.Select((p,i) => (p.Tab ? "\t" : i == 0 ? "" : Pieces[i-1].Joint)+p.Text.Text[p.Start..p.End]));
}
