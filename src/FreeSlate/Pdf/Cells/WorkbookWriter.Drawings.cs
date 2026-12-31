using System.Text;
using FreeSlate.Html;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Pdf;

/// <summary>Pictures and drawings lie over the cells. Each keeps its place between them.</summary>
sealed partial class WorkbookWriter
{
    readonly FlowSketch sketches;

    void Draw(Worksheet to,CellSheet sheet)
    {
        if (!sheet.Strips.Exists(s => s.Figures.Count != 0)) return;
        var places = to.Measured = new DrawingEdits.Geometry(to);
        try
        {
            foreach (var strip in sheet.Strips)
                foreach (var figure in strip.Figures)
                {
                    token.ThrowIfCancellationRequested();
                    var (x,y,r,t) = figure.Box;
                    // The first column can be the one at the right.
                    var (left,top) = At(sheet.Backwards ? r : x,y);
                    var (right,bottom) = At(sheet.Backwards ? x : r,t);
                    if (right-left < .75 && bottom-top < .75) continue;
                    if (Draw(to,figure,sheet.Backwards,left,top,Math.Max(right-left,.75),Math.Max(bottom-top,.75)) is not { } drawing) continue;
                    if (Said(figure) is { Length:>0 } said) drawing.Description = said;
                    if (figure.Target is { } target && Goal(target) is { } goal) drawing.Link = goal;

                    (double X,double Y) At(double x,double y)
                    {
                        var (column,across) = Between(sheet.Columns,sheet.Across(x-strip.Shift));
                        var (row,down) = Between(strip.Edges,y);
                        var (px,py) = places.Place((column,0,row+strip.First,0));
                        var (nx,ny) = places.Place((column+1,0,row+strip.First+1,0));
                        return (Math.Max(0,(px+across*(nx-px))/12700),Math.Max(0,(py+down*(ny-py))/12700));
                    }
                }
        }
        finally { to.Measured = null; }
    }

    // In which row or column a place lies, and how far down or to the right. Beyond the last one it goes on as in that.
    static (int Index,double Share) Between(double[] edges,double at)
    {
        int index = Array.BinarySearch(edges,at);
        index = Math.Clamp(index < 0 ? ~index-1 : index,0,edges.Length-2);
        return (index,(at-edges[index])/(edges[index+1]-edges[index]));
    }

    SheetDrawing? Draw(Worksheet to,FlowFigure figure,bool backwards,double left,double top,double wide,double high)
    {
        // A picture alone stays the file that it is.
        if (figure is { Texts.Count:0, Marks: [{ Mark:ContentTrace.ImageMark image } own] } && sketches.Bytes(own,image) is { Data.Length:>0 } file)
        {
            var m = image.Ctm.Then(new Matrix(file.Part.R-file.Part.X,0,0,file.Part.T-file.Part.Y,file.Part.X,1-file.Part.T));
            double w = double.Hypot(m.A,m.B), h = double.Hypot(m.C,m.D);
            if (w > .01 && h > .01)
            {
                var (x,y) = m.Map((.5,.5));
                var box = figure.Box;
                double across = wide/(box.R-box.X), down = high/(box.T-box.Y);
                (x,y) = (left+(backwards ? box.R-x : x-box.X)*across,top+(y-box.Y)*down);
                bool upright = Math.Abs(m.B) < .001*w && Math.Abs(m.C) < .001*h, turned = m.A*-m.D-m.B*-m.C < 0;
                (w,h) = (w*across,h*down);
                if (x-w/2 >= 0 && y-h/2 >= 0)
                {
                    var drawing = to.AddPicture(file.Data,x-w/2,y-h/2,w,h);
                    if (!upright) drawing.Rotation = Math.Atan2(m.B,m.A)*180/Math.PI;
                    else if (m.A < 0) drawing.Flip();
                    if (upright ? m.D > 0 : turned) drawing.Flip(down:true);
                    if (upright)
                    {
                        // What a clip path leaves of it.
                        double[] cut = [(left-(x-w/2))/w,(top-(y-h/2))/h,(x+w/2-left-wide)/w,(y+h/2-top-high)/h];
                        for (int i = 0; i < 4; i++) cut[i] = cut[i] < .003 ? 0 : cut[i];
                        if (m.A < 0 != backwards) (cut[0],cut[2]) = (cut[2],cut[0]);
                        if (m.D > 0) (cut[1],cut[3]) = (cut[3],cut[1]);
                        if (cut.Any(c => c > 0) && cut[0]+cut[2] < 1 && cut[1]+cut[3] < 1) drawing.Crop = (cut[0],cut[1],cut[2],cut[3]);
                    }
                    return drawing;
                }
            }
        }
        var marks = figure.Marks.Concat(figure.Texts.SelectMany(t => t.Source.Lines).SelectMany(l => sketches.Drawn(l.Letters)));
        return sketches.Draw(marks,figure.Box) is { } drawn ? to.AddPicture(drawn,left,top,wide,high) : null;
    }

    // A header has room for one picture at each side and one in the middle. What stands there together becomes one.
    bool Emblem(Worksheet to,List<FlowFigure> figures,(double X,double Y,double R,double T) box,HeaderFooterPlace place,HeaderFooterPages pages,double scale)
    {
        double wide = box.R-box.X, high = box.T-box.Y;
        byte[]? file = null;
        if (figures is [{ Texts.Count:0, Marks: [{ Mark:ContentTrace.ImageMark image } own] }] && image.Ctm is { A:>0, D:<0 } m && Math.Abs(m.B)+Math.Abs(m.C) < .001*(m.A-m.D) && Math.Abs(m.A-wide) < .02*wide+.5 && Math.Abs(-m.D-high) < .02*high+.5 &&
            sketches.Bytes(own,image) is { Data.Length:>0, Part: { X:<.003, Y:<.003, R:>.997, T:>.997 } } whole) file = whole.Data;
        file ??= sketches.Draw(figures.SelectMany(f => f.Marks).OrderBy(m => m.Mark.Look?.Order ?? 0),box);
        if (file == null) return false;
        var made = to.SetHeaderPicture(place,file,pages);
        made.KeepsProportions = false;
        // Measured: on paper it grows in width as the columns do, and in height as the rows do.
        (made.Width,made.Height) = (Math.Max(1,Math.Round(wide/scale/Paper.Point*metrics.ScreenDigit/metrics.PrinterDigit))*.75,Math.Max(1,Math.Round(high/scale/Paper.Point*metrics.ScreenRow/metrics.PrinterRow))*.75);
        return true;
    }

    static string? Said(FlowFigure figure)
    {
        if (figure.Marks.Select(m => m.Item).OfType<PdfPictureItem>().Select(p => p.Description).FirstOrDefault(d => !string.IsNullOrWhiteSpace(d)) is { } own) return own;
        var words = new StringBuilder();
        foreach (var mark in figure.Marks)
            if (mark.Says != null) words.Append(mark.Says);
        foreach (var text in figure.Texts.OrderBy(t => t.Box.Y).ThenBy(t => t.Box.X)) words.Append(words.Length == 0 ? "" : "; ").Append(text.Text.Replace('\n',' ').Trim());
        return words.Length > 1000 ? words.ToString(0,1000) : words.ToString();
    }
}
