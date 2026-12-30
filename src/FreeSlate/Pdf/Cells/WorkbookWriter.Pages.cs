using System.Globalization;
using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Pdf;

/// <summary>A sheet prints like the pages it was made of: on the same paper, with the same rows on each page, with their headers and footers.</summary>
sealed partial class WorkbookWriter
{
    readonly PrintMetrics metrics;
    // Measured: a line of a header stands eight pixels inside its margins.
    const double Inset = 8*Paper.Point;

    // Columns and rows are whole pixels of the screen and grow on the printer as the usual font does. What one of them is too wide or too narrow the next one makes good.
    void Size(Worksheet to,CellSheet sheet)
    {
        int percent = (int)Math.Round(100*sheet.Scale);
        double at = 0, had = 0;
        for (int i = 0; i+1 < sheet.Columns.Length; i++)
        {
            at += sheet.Columns[i+1]-sheet.Columns[i];
            double wide = Math.Max(.4,at-had)/sheet.Scale;
            // A column has at most 255 characters.
            if (wide > 120*usual.Size)
            {
                to.SetColumnWidth(i,i,255);
                had = at;
                continue;
            }
            to.SetColumnCentimeters(i,i,wide/72*2.54);
            had += PrintMetrics.Scaled(metrics.Column(to.ColumnPixels(i)),percent)*Paper.Point;
        }
        (at,had) = (0,0);
        double[] needs = Needs(sheet);
        for (int i = 0; i < sheet.Heights.Count; i++)
        {
            at += sheet.Heights[i];
            // What several lines need more is not taken from the rows below them.
            if (needs[i] > at-had) at = had+needs[i];
            double pixels = Math.Max(1,(at-had)/Paper.Point);
            // Sheets keep quarters of a point.
            int guess = (int)Math.Round(pixels/sheet.Scale*3*metrics.ScreenRow/metrics.PrinterRow), quarters = Enumerable.Range(guess-2,5).Select(q => Math.Clamp(q,1,1638)).MinBy(q => Math.Abs(High(q)-pixels));
            to.SetRowHeight(i,i,quarters*.25);
            had += High(quarters)*Paper.Point;
            if (at-had > 2) had = at;
        }

        int High(int quarters) => PrintMetrics.Scaled(metrics.Row(quarters*.25),percent);
    }

    // How high rows have to be for the lines in their cells. Excel sets them farther apart than other programs do, and what has no room is cut off.
    double[] Needs(CellSheet sheet)
    {
        var result = new double[sheet.Heights.Count];
        if (flow.Exact) return result;
        foreach (var piece in sheet.Pieces)
        {
            if (piece.Turns != 0 || piece.Rows == 1 && piece.Rest.Count == 0) continue;
            double need = piece.Texts.Concat(piece.Rest).Sum(t => (t.Text.Rows-(t.Beside ? 1 : 0))*Pitch(t.Text.Look)), had = 0;
            for (int row = piece.Row; row <= piece.LastRow; row++) had += Math.Max(sheet.Heights[row],result[row]);
            if (need > had) result[piece.LastRow] = Math.Min(330*sheet.Scale,Math.Max(sheet.Heights[piece.LastRow],result[piece.LastRow])+need-had);
        }
        return result;

        double Pitch(FlowLook look) => PrintMetrics.PrinterLine(book.Faces.Font(look.Font,0,look.Bold,look.Italic).Data,PrintMetrics.PrinterSize(Rounded(look.Size,sheet.Scale)))*Paper.Point*sheet.Scale;
    }

    /// <param name="before">How many pages the sheets before it have.</param>
    void Print(Worksheet to,CellSheet sheet,int before)
    {
        if (sheet.Pages.Count == 0) return;
        var page = sheet.Pages[0].Sheet;
        double wide = page.Width, high = page.Height, left = Math.Max(0,sheet.Columns[0]), top = sheet.Strips.Count == 0 ? 54 : Math.Max(0,sheet.Strips[0].Edges[0]);
        // 18.4.36. The paper is named by its size when it stands upright.
        bool across = wide > high;
        int paper = Paper.Number(Math.Min(wide,high)/72*25.4,Math.Max(wide,high)/72*25.4);
        bool known = paper != 0;
        if (!known)
        {
            paper = flow.Language is "en-US" or "en-CA" ? 1 : 9;
            var (one,other) = Paper.Size(paper);
            (wide,high) = across ? (other/25.4*72,one/25.4*72) : (one/25.4*72,other/25.4*72);
            (left,top) = (Math.Min(left,.1*wide),Math.Min(top,.1*high));
        }
        string? rows = sheet.Titles.Count == 0 ? null : string.Create(CultureInfo.InvariantCulture,$"{sheet.Titles.Min(p => p.Row)+1}:{sheet.Titles.Max(p => p.LastRow)+1}");
        string? columns = sheet.Sides.Count == 0 ? null : $"{CellRef.ColumnName(sheet.Sides.Min(p => p.Column))}:{CellRef.ColumnName(sheet.Sides.Max(p => p.LastColumn))}";
        if (rows != null || columns != null) to.SetPrintTitles(rows,columns);
        var turned = across ? PageOrientation.Landscape : PageOrientation.Portrait;
        if (sheet.Alone)
        {
            to.PageSetup = new() { Orientation = turned, PaperSize = paper, Fit = new(1,0) };
            return;
        }
        // Several sheets one below the other can have papers of different sizes.
        bool several = sheet.Pages.Exists(p => p.From != 0);
        known &= !several || sheet.Pages.TrueForAll(p => Math.Abs(p.Sheet.Width-page.Width)+Math.Abs(p.Sheet.Height-page.Height) < 2);
        // How much the pages have on them.
        double[] walls = [sheet.Columns[0],.. sheet.Walls.Where(_ => !several).Select(w => sheet.Columns.MinBy(c => Math.Abs(c-w))).Distinct().Where(w => w > sheet.Columns[0]),sheet.Columns[^1]];
        double widest = walls.Zip(walls.Skip(1),(a,b) => b-a).Max(), highest = 0;
        bool whole = sheet.Pages.TrueForAll(p => p.Strips.Count < 2);
        foreach (var strip in sheet.Strips) highest = Math.Max(highest,strip.Edges[^1]-(strip.Top is double begin && sheet.Titles.Count != 0 ? sheet.Strips[0].Edges[0] : strip.Edges[0]));
        double room = wide-left-widest-1.5, right = Room(left,room), bottom = whole ? Room(54,high-top-highest-1.5) : 54;
        bool middle = known && (sheet.Middle || sheet.Pages.Count == 1 && left > 72 && Math.Abs(left+widest/2-wide/2) < 2), center = known && sheet.Pages.Count == 1 && whole && top > 90 && Math.Abs(top+highest/2-high/2) < 3;
        if (middle) (left,right) = (Math.Min(50.4,left),Math.Min(50.4,left));
        // What stands above and below tells more about the margins. It can also be bound to the edges of the paper. The first margin is the one at which the columns begin.
        FlowSheet[] headed = [.. new[] { sheet.Usual, sheet.First, sheet.Even }.OfType<FlowSheet>()];
        (double X,double R)[] around = [.. headed.SelectMany(p => flow.Running(p,true).Concat(flow.Running(p,false))).Select(l => Across(l.Text.Box)),.. headed.SelectMany(p => flow.Emblems(p,true).Concat(flow.Emblems(p,false))).Select(Out)];
        double off = around.Sum(l => Way(l,right));
        foreach (double other in around.SelectMany(l => new[] { wide-Inset-l.R, left+wide-l.X-l.R }).Where(o => o > 10 && o < (middle ? .3*wide : room)).ToArray())
            if (around.Sum(l => Way(l,other)) is var sum && sum < off-1) (off,right) = (sum,other);
        bool aligned = around.Length == 0 || off <= around.Sum(Fixed)+1;
        if (center) (top,bottom) = (54,54);
        var (above,below) = (Edge(true),Edge(false));
        var setup = new PageSetup
        {
            Orientation = turned, PaperSize = paper, Scale = (int)Math.Round(100*sheet.Scale), Fit = known ? null : new(1,0),
            Margins = new((backwards ? right : left)/72,(backwards ? left : right)/72,top/72,bottom/72,(above ?? 21.6)/72,(below ?? 21.6)/72), CenterHorizontally = middle, CenterVertically = center,
            OverThenDown = sheet.Pages.Count > 2 && sheet.Pages[1] is { Down:0, Over:1 } && sheet.Pages.Exists(p => p.Down > 0),
            FirstPageNumber = sheet.Number is int first && first != before+1 ? first : null,
            HeadersAlign = aligned, HeadersScale = sheet.Scale == 1 || flow.Running(sheet.Usual!,true).Concat(flow.Running(sheet.Usual!,false)).All(l => l.Text.Look.Size/sheet.Scale is var size && Math.Abs(size-Math.Round(size)) < .05+.012*size)
        };
        double share = setup.HeadersScale ? sheet.Scale : 1;
        setup = setup with { Header = Said(sheet.Usual!,true,HeaderFooterPages.All), Footer = Said(sheet.Usual!,false,HeaderFooterPages.All) };
        if (sheet.First is { } one1) setup = setup with { DifferentFirstPage = true, FirstHeader = Said(one1,true,HeaderFooterPages.First), FirstFooter = Said(one1,false,HeaderFooterPages.First) };
        if (sheet.Even is { } two) setup = setup with { DifferentEvenPages = true, EvenHeader = Said(two,true,HeaderFooterPages.Even), EvenFooter = Said(two,false,HeaderFooterPages.Even) };
        to.PageSetup = setup;
        foreach (int row in sheet.Breaks) to.AddRowBreak(row);
        foreach (double wall in walls[1..^1]) to.AddColumnBreak(Array.IndexOf(sheet.Columns,wall));
        if (!known || !whole || sheet.Strips.Exists(s => s.More > 0)) return;
        // A pixel too much would send a row or a column to a page of its own.
        var least = (backwards ? setup.Margins with { Left = 0 } : setup.Margins with { Right = 0 }) with { Bottom = 0 };
        for (int i = 0; i < 8 && to.PageRanges().Count > sheet.Pages.Count; i++)
            to.PageSetup = i switch
            {
                0 => setup with { Margins = least },
                7 => setup,
                _ => setup with { Margins = least, Scale = Math.Max(10,setup.Scale-2*i) }
            };

        (double X,double R) Across((double X,double Y,double R,double T) box) => backwards ? (page.Width-box.R,page.Width-box.X) : (box.X,box.R);

        // A picture goes to the margins.
        (double X,double R) Out(FlowFigure figure) => Across(figure.Box) is var (x,r) ? (x-Inset,r+Inset) : default;

        static double Room(double wanted,double free) => Math.Clamp(free,0,Math.Max(18,Math.Min(54,wanted)));

        // How far a text is from the place that a section of a header has.
        double Way((double X,double R) text,double right) => Math.Min(Math.Min(Math.Abs(text.X-left-Inset),Math.Abs(wide-right-Inset-text.R)),Math.Abs(text.X+text.R-left-wide+right)/2);
        double Fixed((double X,double R) text) => Math.Min(Math.Min(Math.Abs(text.X-54-Inset),Math.Abs(wide-54-Inset-text.R)),Math.Abs(text.X+text.R-wide)/2);

        // How far the first line of a header is from the edge of the paper, or the last one of a footer.
        double? Edge(bool top)
        {
            var lines = headed.SelectMany(p => flow.Running(p,top)).ToArray();
            double? drawn = headed.SelectMany(p => flow.Emblems(p,top)).Select(f => (double?)Math.Clamp(top ? f.Box.Y : page.Height-f.Box.T,0,.4*page.Height)).Min();
            if (lines.Length == 0) return drawn;
            var line = top ? lines.MinBy(l => l.Baseline)! : lines.MaxBy(l => l.Baseline)!;
            var (over,under) = Reach(line.Text.Look);
            // Measured: a single line stands eight pixels farther inside.
            double way = (top ? line.Baseline-over : page.Height-line.Baseline-under)-8*Paper.Point;
            return Math.Clamp(Math.Min(way,drawn ?? way),0,.4*page.Height);
        }

        // How far a line reaches above its baseline and below it.
        (double Above,double Below) Reach(FlowLook look) => Far(look.Font,look.Size,look.Bold,look.Italic);
        (double Above,double Below) Far(string font,double size,bool bold,bool italic)
        {
            var data = book.Faces.Font(font,0,bold,italic).Data;
            int pixels = PrintMetrics.PrinterSize(size);
            var (ascent,_,leading) = PrintMetrics.Vertical(data,pixels);
            return ((ascent+leading)*Paper.Point,(PrintMetrics.PrinterLine(data,pixels)-ascent-leading)*Paper.Point);
        }

        // 18.3.1.39. A header or a footer in codes. What stands closest to the middle of the page belongs there, and everything else to one of its sides.
        PageText Said(FlowSheet from,bool top,HeaderFooterPages pages,bool codes = true)
        {
            // Each line, or the picture, with the room that it takes. What stands at the same height is one line.
            var lines = flow.Running(from,top).ConvertAll(l => (Side:Side(Across(l.Text.Box)),Top:l.Baseline-Reach(l.Text.Look).Above,Bottom:l.Baseline+Reach(l.Text.Look).Below,Level:l.Baseline,l.Text.Box.X,Line:(CellLine?)l));
            // The first part of a header stands at the left even if the first column stands at the right. Each of them can have one picture.
            foreach (var group in flow.Emblems(from,top).GroupBy(f => Side(Out(f))).ToArray())
            {
                var box = group.Select(f => f.Box).Aggregate(ContentTrace.Union);
                if (!Emblem(to,[.. group],box,(HeaderFooterPlace)((top ? 0 : 3)+group.Key),pages,share)) continue;
                // Measured: it stands 16 pixels lower than its line begins. A line of text beside it stands at its foot, and any other one below it.
                double first = box.Y-16*share*Paper.Point, next = box.T;
                for (int i = 0; i < lines.Count; i++)
                    if (lines[i] is var line && line.Side == group.Key && line.Level > box.Y+.3*line.Line!.Text.Look.Size && line.Level < box.T+.3*line.Line.Text.Look.Size)
                    {
                        double high = line.Bottom-line.Top;
                        lines[i] = next == box.T ? line with { Top = first, Bottom = next, Level = next } : line with { Top = next, Bottom = next+high, Level = next+high };
                        next = lines[i].Bottom+.01;
                    }
                lines.Add((group.Key,first,box.T,box.T,box.X,null));
            }
            if (lines.Count == 0) return new();
            double start = lines.Min(l => l.Top), end = lines.Max(l => l.Bottom);
            string[] parts = ["","",""];
            foreach (var part in lines.GroupBy(l => l.Side))
            {
                var said = new StringBuilder();
                var now = new CellFont { Name = usual.Name, Size = usual.Size };
                double last = start;
                bool begun = false;
                foreach (var line in part.Order(Comparer<(int Side,double Top,double Bottom,double Level,double X,CellLine? Line)>.Create(static (a,b) => Math.Abs(a.Level-b.Level) > 1 ? a.Level.CompareTo(b.Level) : a.X.CompareTo(b.X))))
                {
                    // Lines without anything between them are as high as the font makes them that was used last.
                    double gap = line.Top-last;
                    int empty = Empty(gap,now);
                    if (!begun) said.Append('\n',top ? empty : 0);
                    else if (gap < -.5*(line.Bottom-line.Top)) said.Append(' ');
                    else said.Append('\n',1+empty);
                    (last,begun) = (line.Bottom,true);
                    if (line.Line == null) said.Append("&G");
                    else
                        foreach (var (text,kind,look) in Runs(line.Line)) Put(said,ref now,text,kind,look);
                }
                if (!top) said.Append('\n',Empty(end-last,now));
                parts[part.Key] = said.ToString();
            }
            var result = new PageText(parts[0],parts[1],parts[2]);
            if (result.ToString().Length <= 255) return result;
            return codes ? Said(from,top,pages,codes:false) : new(Short(parts[0]),Short(parts[1]),Short(parts[2]));

            // How many empty lines fill some room.
            int Empty(double room,CellFont now)
            {
                var (over,under) = Far(now.Name,now.Size*share,now.Bold,now.Italic);
                return Math.Clamp((int)Math.Round(room/(over+under)),0,12);
            }

            int Side((double X,double R) text)
            {
                var (x,r) = text;
                var (first,last) = aligned ? (left,right) : (54,54);
                double one = Math.Abs(x-first-Inset), two = Math.Abs(x+r-first-wide+last)/2, three = Math.Abs(wide-last-Inset-r);
                int side = one <= two && one <= three ? 0 : two <= three ? 1 : 2;
                return forwards ? side : 2-side;
            }

            void Put(StringBuilder said,ref CellFont now,string text,FlowNumber? kind,FlowLook look)
            {
                string own = kind switch { FlowNumber.Page => "&P", FlowNumber.All => "&N", _ => text.Replace("&","&&",StringComparison.Ordinal) };
                if (codes)
                {
                    int size = Math.Max(1,(int)Math.Round(look.Size/share));
                    bool sized = size != (int)Math.Round(now.Size) || size != now.Size;
                    if (sized) said.Append('&').Append(size);
                    // A digit behind the size would be a part of it.
                    if (look.Font != now.Name || sized && own is [>= '0' and <= '9',..])
                    {
                        said.Append("&\"").Append(look.Font).Append(",Regular\"");
                        now = now with { Bold = false, Italic = false };
                    }
                    if (look.Bold != now.Bold) said.Append("&B");
                    if (look.Italic != now.Italic) said.Append("&I");
                    if (look.Below != (now.Underline == UnderlineStyle.Single)) said.Append("&U");
                    if (look.Through != now.Strike) said.Append("&S");
                    StyleColor? color = look.Color == 0 ? null : StyleColor.FromRgb(look.Color);
                    if (color != now.Color) said.Append("&K").Append(look.Color.ToString("X6",CultureInfo.InvariantCulture));
                    now = new() { Name = look.Font, Size = size, Bold = look.Bold, Italic = look.Italic, Underline = look.Below ? UnderlineStyle.Single : UnderlineStyle.None, Strike = look.Through, Color = color };
                }
                said.Append(own);
            }
        }

        static string Short(string text) => text.Length <= 80 ? text : text[..80].TrimEnd('&');
    }

    // The parts of a line with the same look, and its numbers.
    static IEnumerable<(string Text,FlowNumber? Kind,FlowLook Look)> Runs(CellLine line)
    {
        string text = line.Text.Text.TrimEnd();
        foreach (var (start,end,look) in line.Text.Runs)
        {
            int at = start;
            foreach (var (from,to,kind) in line.Numbers)
            {
                if (from < at || to > end) continue;
                if (from > at) yield return (Plain(text,at,from),null,look);
                yield return ("",kind,look);
                at = to;
            }
            if (at < Math.Min(end,text.Length)) yield return (Plain(text,at,Math.Min(end,text.Length)),null,look);
        }

        static string Plain(string text,int from,int to) => text[from..to].Replace('\u00a0',' ').Replace('\t',' ').Replace("\u00ad","",StringComparison.Ordinal).Replace('\n',' ');
    }
}
