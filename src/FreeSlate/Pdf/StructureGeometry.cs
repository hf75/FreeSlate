namespace FreeSlate;

/// <summary>A border edge in logical order. Missing colour denotes the
/// initial text fill colour. Zero thickness suppresses the edge.</summary>
public sealed record PdfStructureEdge(string Edge,double Padding,string Style,double Thickness,IReadOnlyList<double>? Color);

public sealed record PdfStructureBox(PdfViewBox Content,PdfViewBox Allocation,PdfViewBox Background);

/// <summary>Logical size of a piece of content. The size of an illustration
/// can instead come from its BBox, Width or Height attributes.</summary>
public readonly record struct PdfStructureSize(double Inline,double Block);

/// <summary>One graphics object in displayed coordinates, optionally
/// restricted to its enclosing form or other explicit clip rectangle.</summary>
public readonly record struct PdfStructureGraphic(PdfViewBox Bounds,PdfViewBox? Clip=null)
{
    /// <summary>Intrinsic dimensions for a measured run or table cell.
    /// The caller supplies transformed object and clipping bounds in a
    /// common coordinate system. Fully clipped objects have no extent.</summary>
    public static PdfStructureSize Extent(IEnumerable<PdfStructureGraphic> objects,PdfWritingMode mode)
    {
        ArgumentNullException.ThrowIfNull(objects);
        double left=double.PositiveInfinity,top=left,right=double.NegativeInfinity,bottom=right;
        foreach (var (b,clip) in objects)
        {
            if (!b.Valid || clip is { Valid:false }) throw new ArgumentOutOfRangeException(nameof(objects));
            double x0=b.Left,y0=b.Top,x1=b.Left+b.Width,y1=b.Top+b.Height;
            if (clip is { } limit)
            {
                x0=Math.Max(x0,limit.Left);
                y0=Math.Max(y0,limit.Top);
                x1=Math.Min(x1,limit.Left+limit.Width);
                y1=Math.Min(y1,limit.Top+limit.Height);
            }
            if (x1<=x0 || y1<=y0) continue;
            left=Math.Min(left,x0);
            right=Math.Max(right,x1);
            top=Math.Min(top,y0);
            bottom=Math.Max(bottom,y1);
        }
        if (right<=left || bottom<=top) return default;
        if (!double.IsFinite(right-left+bottom-top)) throw new ArgumentOutOfRangeException(nameof(objects));
        return mode.Vertical ? new(bottom-top,right-left) : new(right-left,bottom-top);
    }
}

public sealed partial class PdfStructureStyle
{
    /// <summary>Effective padding, style, colour and thickness for the
    /// before, after, start and end edges, in that order.</summary>
    public IReadOnlyList<PdfStructureEdge> Borders()
    {
        object? style = Value("BorderStyle"), color = Value("BorderColor");
        object? padding = Value("Padding"), thickness = Value("BorderThickness");
        string[] names = [WritingMode.Before,WritingMode.After,WritingMode.Start,WritingMode.End];
        static object? Edge(object? item,int i) => item is object?[] {Length:4} all ? all[i] : item;
        var edges = new PdfStructureEdge[4];
        for (int i=0;i<edges.Length;i++)
        {
            string paint = Edge(style,i) as string ?? "None";
            object? rgb = Edge(color,i);
            double[]? triplet = rgb is object?[] {Length:3} raw && raw.All(n => n is double d && d is >=0 and <=1)
                ? raw.Cast<double>().ToArray() : null;
            double size = paint is "None" or "Hidden" || color is object?[] {Length:4} && rgb==null
                ? 0 : Math.Max(0,Edge(thickness,i) as double? ?? 0);
            edges[i] = new(names[i],Edge(padding,i) as double? ?? 0,paint,size,triplet);
        }
        return edges;
    }

    /// <summary>Split the reference area in reading order. Missing widths
    /// share the available extent equally. Supplied widths are not scaled.</summary>
    public IReadOnlyList<PdfViewBox> Columns(PdfViewBox area)
    {
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        int count = Count("ColumnCount");
        if (count > 65536) throw new InvalidDataException("Column limit.");
        static double At(object? value,int n,double fallback)
        {
            if (value is object?[] {Length:>0} list) value=list[Math.Min(n,list.Length-1)];
            return value is double d ? d : fallback;
        }
        object? widths = Value("ColumnWidths"), gaps = Value("ColumnGap");
        double available = WritingMode.InlineSize(area);
        for (int i=0;i<count-1;i++) available -= At(gaps,i,0);
        double width = available/count;
        var result = new PdfViewBox[count];
        double start = 0;
        for (int i=0;i<count;i++)
        {
            double extent = Math.Max(0,At(widths,i,width));
            result[i] = WritingMode.Rectangle(area,start,0,extent,WritingMode.BlockSize(area));
            start += extent+At(gaps,i,0);
        }
        return result;
    }

    /// <summary>Use the actual graphic bounds supplied by the caller if
    /// the element specifies no bounding box or numeric dimensions.</summary>
    public PdfStructureSize Measure(PdfStructureSize intrinsic)
    {
        if (!double.IsFinite(intrinsic.Inline+intrinsic.Block) || intrinsic.Inline<0 || intrinsic.Block<0)
            throw new ArgumentOutOfRangeException(nameof(intrinsic));
        if (!(IsIllustration || IsCell || Element.Role is "Table" or "Annot" or "Artifact")) return intrinsic;
        if (Value("BBox") is object?[] {Length:4} box && box[0] is double x0 && box[1] is double y0 &&
            box[2] is double x1 && box[3] is double y1)
        {
            double w=Math.Abs(x1-x0), h=Math.Abs(y1-y0);
            intrinsic = WritingMode.Vertical ? new(h,w) : new(w,h);
        }
        if (Element.Role is "Annot" or "Artifact") return intrinsic;
        return new(Math.Max(0,Number("Width",intrinsic.Inline)),Math.Max(0,Number("Height",intrinsic.Block)));
    }

    /// <summary>Offsets and extents are logical, relative to area. The
    /// allocation includes block spacing. Padding alters only the background.</summary>
    public PdfStructureBox Rectangles(PdfViewBox area,double start,double before,PdfStructureSize size,
        bool first=false,bool last=false)
    {
        return Rectangles(WritingMode,area,start,before,size,first,last);
    }

    internal PdfStructureBox Rectangles(PdfWritingMode mode,PdfViewBox area,double start,double before,
        PdfStructureSize size,bool first,bool last)
    {
        var content = mode.Rectangle(area,start,before,size.Inline,size.Block);
        double leading = Category=="Block" && !first ? Number("SpaceBefore") : 0;
        double trailing = Category=="Block" && !last ? Number("SpaceAfter") : 0;
        var allocation = mode.Rectangle(area,start,before-leading,size.Inline,Math.Max(0,size.Block+leading+trailing));
        var edges = Borders();
        var background = mode.Rectangle(area,start-edges[2].Padding,before-edges[0].Padding,
            Math.Max(0,size.Inline+edges[2].Padding+edges[3].Padding),
            Math.Max(0,size.Block+edges[0].Padding+edges[1].Padding));
        return new(content,allocation,background);
    }

    /// <summary>Requested line height for an inline text run. The default
    /// includes any shift, whereas Auto keeps the unshifted line height.</summary>
    public double LineHeight(double fontSize)
    {
        if (!(fontSize>=0 && double.IsFinite(fontSize))) throw new ArgumentOutOfRangeException(nameof(fontSize));
        return Value("LineHeight") switch
        {
            double n => Math.Max(0,n), "Auto" => 1.2*fontSize, _ => 1.2*fontSize+Math.Abs(BaselineShift)
        };
    }

    /// <summary>Clockwise angle of glyphs in a vertical run. Pass the
    /// character and font properties from the text shaping process.</summary>
    public (int Angle,bool UseVerticalForm) GlyphOrientation(bool fullWidth,bool verticalAlternate)
    {
        if (!WritingMode.Vertical) return (0,false);
        if (Value("GlyphOrientationVertical") is double n && n is >=-180 and <=360 && n%90==0) return ((int)n,false);
        return (fullWidth || verticalAlternate ? 0 : 90,verticalAlternate);
    }
}
