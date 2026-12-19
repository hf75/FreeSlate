using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate
{
    /// <summary>A page in display points with the selected RichMedia appearance
    /// omitted. Bounds are measured from the displayed page's top left.</summary>
    public sealed record PdfRichBackdrop(PageScene Scene,PdfViewBox Bounds);

    public sealed partial class PdfDocument
    {
        public PdfRichBackdrop? RichBackdrop(int index)
        {
            CheckExtraction();
            var item=Media[index];
            if (item.Type!="RichMedia") throw new ArgumentException("Expected RichMedia.",nameof(index));
            if (file.RichBackdrop!=null) throw new InvalidOperationException("Nested RichMedia output.");
            var request=new RichPageDraw(item.Page,item.AnnotationIndex);
            file.RichBackdrop=request;
            try
            {
                var scene=DisplayPageForUsage(item.Page,"View").Scene;
                return request.Bounds is { Valid:true } rect ? new(scene,rect) : null;
            }
            finally { file.RichBackdrop=null; }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal RichPageDraw? RichBackdrop;
    }

    sealed class RichPageDraw(int page,int index)
    {
        internal PdfViewBox? Bounds { get; private set; }

        internal bool Take(int number,int annotation,Matrix matrix,double x,double y,double x2,double y2)
        {
            if (number!=page || annotation!=index) return false;
            double left=matrix.A*x+matrix.C*y+matrix.E,top=matrix.B*x+matrix.D*y+matrix.F;
            double right=matrix.A*x2+matrix.C*y2+matrix.E,bottom=matrix.B*x2+matrix.D*y2+matrix.F;
            Bounds=new(Math.Min(left,right),Math.Min(top,bottom),Math.Abs(left-right),Math.Abs(top-bottom));
            return true;
        }
    }
}
