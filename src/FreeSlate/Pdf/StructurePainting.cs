using System.Globalization;
using System.Text;

namespace FreeSlate;

/// <summary>Graphics state at the beginning of the element's content.
/// Colours are RGB components in [0,1]. StrokeScale converts the initial
/// line width to the same units as the measured layout. Hairline is the
/// smallest line width on the chosen output device.</summary>
public sealed record PdfStructurePaintState(double[]? Fill=null,double[]? Backdrop=null,
    double StrokeWidth=1,double StrokeScale=1,double Hairline=.25);

/// <summary>One ordered paint command in displayed coordinates.</summary>
public sealed record PdfStructurePaint(string Kind,string Style,string? Edge,PdfViewBox Bounds,
    IReadOnlyList<double> Color);

public sealed record PdfStructurePainting(IReadOnlyList<PdfStructurePaint> Layers)
{
    /// <summary>Serialise the background, border and decoration layers of
    /// a reflowed element. Text and illustrations remain separate content.</summary>
    public string ToSvg(PdfViewBox area)
    {
        if (!area.Valid) throw new ArgumentOutOfRangeException(nameof(area));
        static string Number(double n) => n.ToString("G17",CultureInfo.InvariantCulture);
        var svg=new StringBuilder(FormattableString.Invariant(
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{area.Width}\" height=\"{area.Height}\" viewBox=\"{area.Left} {area.Top} {area.Width} {area.Height}\">"));
        foreach (var paint in Layers)
        {
            if (svg.Length>16_000_000) throw new InvalidDataException("Structure painting limit.");
            var b=paint.Bounds;
            if (!b.Valid) continue;
            if (paint.Color.Count!=3 || paint.Color.Any(c=>!(c>=0 && c<=1)))
                throw new ArgumentException("Expected an RGB colour.");
            var color="#"+Convert.ToHexString(paint.Color.Select(c=>(byte)Math.Round(c*255)).ToArray());
            if (paint.Style is "Dotted" or "Dashed")
            {
                bool vertical=paint.Edge is "Left" or "Right";
                double line=vertical ? b.Width : b.Height;
                double start=vertical ? b.Top : b.Left;
                double center=vertical ? b.Left+line/2 : b.Top+line/2;
                double end=start+(vertical ? b.Height : b.Width);
                if (paint.Style=="Dotted")
                {
                    start+=line/2;
                    end=Math.Max(start,end-line/2);
                }
                string dash=paint.Style=="Dotted" ? "0 "+Number(2*line) : Number(3*line)+" "+Number(2*line);
                string cap=paint.Style=="Dotted" ? "round" : "butt";
                string path=vertical ? "M"+Number(center)+" "+Number(start)+"V"+Number(end) :
                    "M"+Number(start)+" "+Number(center)+"H"+Number(end);
                svg.Append(FormattableString.Invariant(
                    $"<path d=\"{path}\" fill=\"none\" stroke=\"{color}\" stroke-width=\"{line}\" stroke-dasharray=\"{dash}\" stroke-linecap=\"{cap}\"/>"));
            }
            else svg.Append(FormattableString.Invariant(
                $"<rect x=\"{b.Left}\" y=\"{b.Top}\" width=\"{b.Width}\" height=\"{b.Height}\" fill=\"{color}\"/>"));
        }
        return svg.Append("</svg>").ToString();
    }
}

public sealed partial class PdfStructureStyle
{
    static double[]? Rgb(object? value) => value is object?[] {Length:3} rgb &&
        rgb.All(v=>v is double n && n is >=0 and <=1) ? rgb.Cast<double>().ToArray() : null;

    /// <summary>Paint one content rectangle, accounting for its padding
    /// and resolved border attributes. Optional line data adds uniform
    /// text decorations across nested inline children.</summary>
    public PdfStructurePainting Paint(PdfViewBox content,PdfStructurePaintState initial,
        PdfStructureLayout? line=null,IReadOnlyList<PdfStructureRun>? runs=null)
    {
        if (!content.Valid) throw new ArgumentOutOfRangeException(nameof(content));
        ArgumentNullException.ThrowIfNull(initial);
        static bool Bad(double[]? samples) => samples!=null &&
            (samples.Length!=3 || samples.Any(c=>!(c>=0 && c<=1)));
        if (Bad(initial.Fill) || Bad(initial.Backdrop) || !(initial.Hairline>0) ||
            !(initial.StrokeWidth>=0 && initial.StrokeScale>=0) ||
            !double.IsFinite(initial.Hairline+initial.StrokeWidth*initial.StrokeScale))
            throw new ArgumentOutOfRangeException(nameof(initial));
        if ((line==null)!=(runs==null) || line!=null && line.Boxes.Count!=runs!.Count)
            throw new ArgumentException("Supply the line and its corresponding runs together.");

        var layers=new List<PdfStructurePaint>();
        var mode=WritingMode;
        var box=Rectangles(content,0,0,new(mode.InlineSize(content),mode.BlockSize(content)),true,true).Background;
        double[] fill=initial.Fill ?? [0,0,0];
        double[]? background=Rgb(Value("BackgroundColor"));
        double[] behind=background ?? initial.Backdrop ?? [1,1,1];
        if (box.Valid && background!=null) layers.Add(new("Background","Solid",null,box,background));
        foreach (var edge in Borders())
        {
            bool vertical=edge.Edge is "Left" or "Right";
            bool near=edge.Edge is "Left" or "Top";
            double width=Math.Min(edge.Thickness,vertical ? box.Width : box.Height);
            if (!(width>0 && box.Valid)) continue;
            var baseColor=edge.Color ?? fill;

            // Relief uses a light and a dark tone blended from the
            // border and the actual background beneath the edge.
            void Band(double inset,double size,bool? dark=null)
            {
                double offset=near ? inset : (vertical ? box.Width : box.Height)-inset-size;
                var bounds=vertical ? new PdfViewBox(box.Left+offset,box.Top,size,box.Height) :
                    new PdfViewBox(box.Left,box.Top+offset,box.Width,size);
                var color=dark is bool shade ? baseColor.Select((c,i)=>.5*c+.2*behind[i]+(shade ? 0 : .3)).ToArray()
                    : baseColor;
                layers.Add(new("Border",edge.Style,edge.Edge,bounds,color));
            }
            switch (edge.Style)
            {
                case "Double":
                    Band(0,width/3);
                    Band(2*width/3,width/3);
                    break;
                case "Inset" or "Outset":
                    Band(0,width,near==(edge.Style=="Inset"));
                    break;
                case "Groove" or "Ridge":
                    Band(0,width/2,near==(edge.Style=="Groove"));
                    Band(width/2,width/2,near!=(edge.Style=="Groove"));
                    break;
                default:
                    Band(0,width);
                    break;
            }
        }

        if (line!=null) Decorate(line,runs!);
        return new(layers.AsReadOnly());

        void Decorate(PdfStructureLayout layout,IReadOnlyList<PdfStructureRun> text)
        {
            // A colour or font change inside an already decorated span
            // must not change its decoration's position or thickness.
            PdfStructureStyle? current=null;
            double low=0, high=0;
            void Finish()
            {
                if (current==null || high<=low) return;
                double width=current.Number("TextDecorationThickness",initial.StrokeWidth*initial.StrokeScale);
                if (width==0) width=initial.Hairline;
                if (!(width>0)) return;
                string style=current.Value("TextDecorationType") as string ?? "None";
                double before=style switch
                {
                    "Overline"=>0, "LineThrough"=>(layout.BlockSize-width)/2, _=>layout.BlockSize-width
                };
                double start=mode.Start switch
                {
                    "Left"=>low-content.Left, "Right"=>content.Left+content.Width-high,
                    "Top"=>low-content.Top, _=>content.Top+content.Height-high
                };
                var rect=mode.Rectangle(content,start,before,high-low,width);
                layers.Add(new("TextDecoration",style,null,rect,Rgb(current.Value("TextDecorationColor")) ?? fill));
            }
            for (int i=0;i<text.Count;i++)
            {
                var run=text[i];
                PdfStructureStyle? owner=run.FontSize.HasValue && !run.Style.IsIllustration ? run.Style : null;
                while (owner!=null && owner.values?.ContainsKey("TextDecorationType")!=true)
                    owner=owner.IsInline ? owner.Parent : null;
                if (owner?.Value("TextDecorationType") is not ("Overline" or "Underline" or "LineThrough")) owner=null;
                if (current!=owner)
                {
                    Finish();
                    current=owner;
                    low=double.PositiveInfinity;
                    high=double.NegativeInfinity;
                }
                if (owner==null) continue;
                var bounds=layout.Boxes[i].Content;
                double origin=mode.Vertical ? bounds.Top : bounds.Left;
                low=Math.Min(low,origin);
                high=Math.Max(high,origin+mode.InlineSize(bounds));
            }
            Finish();
        }
    }
}
