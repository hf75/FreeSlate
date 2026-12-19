using System.Text;
using FreeSlate.Pdf;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate
{
    /// <summary>A text edit cannot fit in all its visible DoNotScroll widgets.</summary>
    public sealed class PdfFieldCapacityException : ArgumentException
    {
        internal PdfFieldCapacityException() : base("Text exceeds the visible area of a PDF field with DoNotScroll.") { }
    }

    public sealed partial class PdfDocument
    {
        // ISO 32000-1 Table 228 and ISO 32000-2 Table 231. A text entry
        // must fit every associated, nonempty widget before an edit commits.
        void CheckFieldFit(PdfFormField field, Dict[] widgets, string value, string? rich)
        {
            if (value.Length == 0 || field.Type != "Tx" || (field.Flags & (1 << 23)) == 0) return;
            if (IsPassword(field)) value = new string('*', value.EnumerateRunes().Count());
            var form = file.Dictionary(file.Catalog.Get("AcroForm"));
            var pagesOf = new Dictionary<Dict,int>();
            long budget = 16_777_216;
            int remaining = 2_000_000;
            foreach (int p in field.Pages)
            {
                if (Page(p).Xfa != null) continue;
                foreach (var raw in file.Array(Page(p).Page.Get("Annots")))
                {
                    if (--remaining < 0) throw new InvalidDataException("PDF field measurement limit.");
                    if (file.Dictionary(raw) is { } item) pagesOf[item] = p;
                }
            }
            foreach (var widget in widgets)
            {
                if (!pagesOf.TryGetValue(widget,out var p) ||
                    file.Rectangle(widget.Get("Rect")) is not [var x,var y,var x2,var y2] ||
                    x2 <= x || y2 <= y) continue;
                if ((budget -= value.Length + (rich?.Length ?? 0) + 32L) < 0)
                    throw new InvalidDataException("PDF field measurement limit.");
                var graphics = new Interpreter(file,fonts,hidden,Page(p),_ => null);
                if (!graphics.FitsField(widget, form, field.Flags, value, rich, x2-x, y2-y))
                    throw new PdfFieldCapacityException();
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        internal bool FitsField(Dict d, Dict? acro, int flags, string value, string? rich, double w, double h)
        {
            var mk = file.Dictionary(d.Get("MK"));
            int angle = ((int)file.Num(mk?.Get("R")) % 360 + 360) % 360;
            if (angle is 90 or 270) (w,h) = (h,w);
            var border = Border(d, AnnotationColor(mk?.Get("BC")));
            double pad = FramePadding(d, border?.Width ?? 0);
            if (w <= 2 * pad || h <= 2 * pad) return false;
            var style = AppearanceStyle(d,acro,editing:true);
            bool styled = RichField(flags);
            return FieldTextBox(new State(Matrix.Identity,[]),d,style,value,w,h,pad,flags,
                CombCells(d,flags),styled ? rich : null,measure:true);
        }

        static bool RichField(int flags) => (flags & ((1 << 25) | (1 << 13))) == (1 << 25);

        double FramePadding(Dict d, double width) =>
            width * (file.Name(file.Dictionary(d.Get("BS"))?.Get("S")) is "B" or "I" ? 2 : 1);

        int CombCells(Dict d,int flags)
        {
            if ((flags & ((1 << 24) | (1 << 12))) != (1 << 24)) return 0;
            int count = (int)file.Num(Inherited(d, "MaxLen"));
            return count is > 0 and <= 65536 ? count : 0;
        }

        bool FieldTextBox(State s, Dict d, LabelStyle style, string value, double w, double h, double pad,
            int flags, int comb, object? rich, bool measure = false)
        {
            double inset = comb > 0 ? 0 : pad + Math.Min(2, (w - pad * 2) / 8);
            return DrawTextBox(s,style,value,inset,pad,w-inset*2,h-pad*2,(flags & (1 << 12)) != 0,comb,
                rich,RichField(flags) ? file.Text(file.TerminalAttribute(d,"DS")) : "",measure:measure);
        }
    }
}
