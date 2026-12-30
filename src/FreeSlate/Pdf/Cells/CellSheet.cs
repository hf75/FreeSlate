namespace FreeSlate.Pdf;

/// <summary>A text on a page, or the part of one before or behind a tab.</summary>
readonly record struct CellText(FlowText Text,int Start,int End,(double X,double Y,double R,double T) Box)
{
    /// <summary>Whether it stands on the same line as the one before it in its cell.</summary>
    internal bool Beside { get; init; }
    /// <summary>Whether there is more room between them than between two words.</summary>
    internal bool Far { get; init; }
    /// <summary>Whether it goes on from the one before it on a line of its own, only because there was no more room.</summary>
    internal bool On { get; init; }
    internal string Said => Text.Text[Start..End];
}

/// <summary>What stands in one cell of a sheet, or in several that are one: a text or several, one below the other.</summary>
sealed class CellPiece
{
    internal readonly List<CellText> Texts = [];
    /// <summary>What does not fit on the page and stands at the top of the next one.</summary>
    internal readonly List<CellText> Rest = [];
    /// <summary>What its letters fill, from the top of the capitals in the first line to a little below the last one.</summary>
    internal (double X,double Y,double R,double T) Box;
    /// <summary>The lines around it, if it has some on all four sides.</summary>
    internal FlowRoom? Room;
    /// <summary>The lines on its left and on its right, if its cell has no others.</summary>
    internal (double Left,double Right)? Lane;
    /// <summary>Where the page cuts it off: at the edges of its cell, of its row, or of all cells of the page.</summary>
    internal FlowRoom? Cut;
    /// <summary>The upper edge of its row and the lower one of its last one, if the page tells them by that.</summary>
    internal (double Top,double Bottom)? Level;
    /// <summary>The cells it fills, counted from the first one of its strip, later from that of its sheet.</summary>
    internal int Row, LastRow, Column, LastColumn;
    /// <summary>Whether these cells are one.</summary>
    internal bool Merged;
    internal PdfTextAlignment Alignment;
    /// <summary>Whether nothing else shows how it is aligned.</summary>
    internal bool Lone;
    /// <summary>Where it stands in a higher cell: 0 at its top, 1 in its middle, 2 at its bottom. Less than 0 if it fills the cell and does not show it.</summary>
    internal int Stands = 2;
    /// <summary>Quarter turns of its text, clockwise.</summary>
    internal int Turns;
    /// <summary>How far it is from the edge of its cell at which it begins or ends.</summary>
    internal double Inset;
    /// <summary>The width of the bracket behind it that stands to the right of the edge at which the numbers above it and below it end.</summary>
    internal double Hangs;
    /// <summary>How far it goes to the left from its place on the page to that in the sheet.</summary>
    internal double Shift;
    internal double Left => Box.X-Shift;
    internal double Right => Box.R-Shift;

    internal FlowText First => Texts[0].Text;
    internal FlowText Last => Texts[^1].Text;
    internal int Rows => Texts.Sum(t => t.Beside ? t.Text.Rows-1 : t.Text.Rows);
    /// <summary>The height at which its first line stands, or what is turned ends.</summary>
    internal double Foot => First.Flat ? First.First : Box.T-.1*Size;
    internal double Size => First.Source.Lines[0].Size;
    /// <summary>Whether it is a single line, which goes on over the cells beside it if they are empty.</summary>
    internal bool Single => Rows == 1 && Rest.Count == 0;
    /// <summary>Whether it is the sign of a currency at the left edge of its cell and the amount at the right one.</summary>
    internal bool Fills => Texts.Count > 1 && Texts[1].Far;
    internal string Said => string.Concat(Texts.Concat(Rest).Select((t,i) => (i == 0 ? "" : t.Far ? "   " : t.Beside || t.On ? " " : "\n")+t.Said));

    internal static CellPiece Of(CellText text) => new() { Texts = { text }, Box = text.Box, Alignment = text.Text.Source.Alignment };
}

/// <summary>A part of a page with rows of its own: the whole page, or one column of a text that runs in several.</summary>
sealed class CellStrip(FlowSheet sheet,FlowRoom room)
{
    internal readonly FlowSheet Sheet = sheet;
    internal FlowRoom Room = room;
    internal readonly List<CellPiece> Pieces = [];
    internal readonly List<FlowRule> Rules = [];
    internal readonly List<FlowSurface> Surfaces = [];
    internal readonly List<FlowFigure> Figures = [];
    internal readonly List<CellBars> Bars = [];
    /// <summary>The tables with lines around their cells.</summary>
    internal readonly List<TableFrame> Frames = [];
    /// <summary>The edges of its rows on the page.</summary>
    internal double[] Edges = [];
    /// <summary>Those of the rows that the page tells by cutting off their texts there.</summary>
    internal readonly List<(double Top,double Bottom)> Levels = [];
    /// <summary>How far everything in it goes to the left. What stands on a page beside another one goes to the right.</summary>
    internal double Shift;
    /// <summary>Where its rows begin, if they go on from another page.</summary>
    internal double? Top;
    /// <summary>How much higher the last one of them is, because it goes on on the next page.</summary>
    internal double More;
    /// <summary>The part on the page beside it that has the same rows.</summary>
    internal CellStrip? Beside;
    /// <summary>Its first row in the sheet.</summary>
    internal int First;
    /// <summary>Whether a page begins with its first row, and at which column it begins if there is a page to its left.</summary>
    internal bool Begins;
    internal int? Start;
}

/// <summary>A sheet of the new workbook.</summary>
sealed class CellSheet
{
    internal string Name = "";
    /// <summary>Whether it is a single table without its page.</summary>
    internal bool Alone;
    internal readonly List<CellPage> Pages = [];
    internal readonly List<CellStrip> Strips = [];
    /// <summary>How large it was printed, 1 for its own size.</summary>
    internal double Scale = 1;
    /// <summary>The size of its columns and rows that nobody has changed.</summary>
    internal (double Wide,double High) Fresh;
    /// <summary>Whether its pages stand in the middle of the paper.</summary>
    internal bool Middle;
    /// <summary>Whether its first column stands at the right, and then the width of its page. All its columns count from there.</summary>
    internal bool Backwards;
    internal double Wide;
    /// <summary>Where something stands among its columns that stands on the page at this place.</summary>
    internal double Across(double x) => Backwards ? Wide-x : x;
    /// <summary>The pages whose headers and footers are those of its first page, of pages with even numbers, and of all others.</summary>
    internal FlowSheet? First, Even, Usual;
    /// <summary>The number of its first page, if it shows one.</summary>
    internal int? Number;
    /// <summary>What stands in the rows that each page had again, and in such columns.</summary>
    internal readonly List<CellPiece> Titles = [], Sides = [];
    /// <summary>Where the pages beside the first one begin.</summary>
    internal readonly List<double> Walls = [];
    /// <summary>The rows with which a new page begins.</summary>
    internal readonly List<int> Breaks = [];
    /// <summary>The edges of its columns, from the left of the page.</summary>
    internal double[] Columns = [];
    internal readonly List<double> Heights = [];
    internal readonly List<CellPiece> Pieces = [];
    internal readonly Dictionary<(int Row,int Column),CellGround> Grounds = [];
    /// <summary>The lines above cells and before them. Those below the last row and behind the last column belong to the next one.</summary>
    internal readonly Dictionary<(int Row,int Column),FlowEdge> Above = [], Before = [];
    /// <summary>Those at the top and at the left of a page. The cells of the page before it cannot have them.</summary>
    internal readonly Dictionary<(int Row,int Column),FlowEdge> Tops = [], Starts = [];
}
