using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate
{
    /// <summary>A rectangular portion of a sheet in points, measured from its
    /// upper left. Page numbers start at one. The offsets position the scaled
    /// print area within the portion. Negative offsets select successive tiles.</summary>
    public sealed record PdfPrintPlacement(int Page,double Left,double Top,double Width,double Height,
        double Scale=1,double OffsetX=0,double OffsetY=0)
    {
        /// <summary>Optional production placement. When omitted the viewer's
        /// print area and print clip continue to apply.</summary>
        public PdfPressPlacement? Press { get; init; }
    }

    /// <summary>One physical sheet. Use several non-overlapping placements for
    /// n-up and one placement per sheet with varying offsets for tiling.</summary>
    public sealed record PdfPrintSheet(double Width,double Height,IReadOnlyList<PdfPrintPlacement> Placements);

    public sealed partial class PdfDocument
    {
        internal PageScene ArrangeForPrint(PdfPrintSheet sheet,int number)
        {
            ArgumentNullException.ThrowIfNull(sheet);
            if (!(sheet.Width is >0 and <=14400 && sheet.Height is >0 and <=14400) ||
                sheet.Placements is not { Count:>0 and <=256 })
                throw new ArgumentException("Invalid PDF print sheet.",nameof(sheet));
            var result=new PageScene { Number=number,Paper=$"sheet{number}",Width=sheet.Width,Height=sheet.Height };
            var canvas=new VectorCanvas(sheet.Width,sheet.Height,number,[]) { PdfOrigin=file.ExportIdentity };
            result.Items.Add(canvas);
            List<PdfPrintPlacement> used=[];
            var print=PreferredFrame(true);
            bool original=ViewerPreferences.EnforcePrintScaling;
            foreach (var cell in sheet.Placements)
            {
                if (cell==null || cell.Page<1 || cell.Page>PageCount || !(cell.Scale is >0 and <=1000) ||
                    original && cell.Scale!=1 || !(cell.Left>=0 && cell.Top>=0 && cell.Width>0 && cell.Height>0 &&
                    cell.Left+cell.Width<=sheet.Width && cell.Top+cell.Height<=sheet.Height) ||
                    !(Math.Abs(cell.OffsetX)<=1e6 && Math.Abs(cell.OffsetY)<=1e6) ||
                    used.Any(q=>cell.Left<q.Left+q.Width && cell.Top<q.Top+q.Height &&
                        q.Left<cell.Left+cell.Width && q.Top<cell.Top+cell.Height))
                    throw new ArgumentException("Invalid, overlapping or prohibited PDF print placement.",nameof(sheet));
                used.Add(cell);
                var frame=cell.Press==null ? PresentedPage(cell.Page,print) : PressFrame(cell.Page,cell.Press);
                if (frame.Xfa!=null) throw new NotSupportedException("Imposition requires native PDF pages.");
                double x=cell.Left+cell.OffsetX,y=cell.Top+cell.OffsetY;
                var area=frame.PresentationClip ?? (Left:0d,Top:0d,Right:frame.Width,Bottom:frame.Height);
                var sheetPage=frame with
                {
                    Width=sheet.Width,Height=sheet.Height,PrintCell=cell,
                    PrintBounds=new(x+area.Left*cell.Scale,y+area.Top*cell.Scale,
                        x+area.Right*cell.Scale,y+area.Bottom*cell.Scale),
                    PresentationClip=(cell.Left,cell.Top,cell.Left+cell.Width,cell.Top+cell.Height),
                    Transform=Matrix.Translate(x,y).Then(Matrix.Scale(cell.Scale,cell.Scale)).Then(frame.Transform)
                };
                var scene=DisplayPageForUsage(cell.Page,"Print",printFrame:sheetPage).Scene;
                if (scene.Items is not [VectorCanvas item]) throw new InvalidDataException("Invalid PDF print scene.");
                canvas.Marks.AddRange(item.Marks);
                canvas.ModernBlendEndpoints??=item.ModernBlendEndpoints;
            }
            return result;
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        // A fixed mark uses the physical cell. All other marks also obey
        // the scaled page edge and PrintClip, including a partial last tile.
        State PrintArea(State state)
        {
            if (page.PrintCell==null) return state;
            var b=page.PrintBounds;
            return Clip(state,[new(Rect(b.Left,b.Bottom,b.Right-b.Left,b.Top-b.Bottom),Matrix.Identity)]);
        }
    }
}
