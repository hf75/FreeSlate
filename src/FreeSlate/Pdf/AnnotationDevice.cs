using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Both flags pivot at the upper left of Rect in default user space.
    // Text notes always have both behaviours, including for supplied APs.
    internal static Matrix AnnotationTransform(Matrix map, int flags, string type, double x, double top, double zoom)
    {
        if (type == "Text") flags |= 8 | 16;
        if ((flags & 16) == 0 && ((flags & 8) == 0 || zoom == 1)) return map;
        var pivot = map.Then(Matrix.Translate(x, top));
        if ((flags & 16) != 0)
        {
            double scale = Math.Sqrt(pivot.A * pivot.A + pivot.B * pivot.B);
            pivot = new(scale, 0, 0, -scale, pivot.E, pivot.F);
        }
        if ((flags & 8) != 0) pivot = pivot.Then(Matrix.Scale(1 / zoom, 1 / zoom));
        return pivot.Then(Matrix.Translate(-x, -top));
    }

    // 12.5.6.22. Use the actual print portion on imposed sheets. The
    // on-screen fallback uses the media box including any crop offset.
    // The AP mapping uses the upright extent, not the rotated quadrilateral.
    State FixedWatermark(State s, Dict fp, ref double x, ref double y, ref double w, ref double h)
    {
        var media = page.MediaBox;
        var coords = new PdfPageCoordinates(page.Transform, 72);
        var a = coords.ToDevice(media[0], media[1]);
        var b = coords.ToDevice(media[2], media[3]);
        if (page.PrintCell is { } area)
        {
            a=(area.Left,area.Top+area.Height);
            b=(area.Left+area.Width,area.Top);
        }
        var matrix = MatrixOf(file.Numbers(fp.Get("Matrix")));
        var placed = Matrix.Translate(
            Math.Min(a.X,b.X) + file.Num(fp.Get("H")) * Math.Abs(b.X-a.X),
            Math.Max(a.Y,b.Y) - file.Num(fp.Get("V")) * Math.Abs(b.Y-a.Y));
        x = matrix.E + Math.Min(0, matrix.A*w) + Math.Min(0, matrix.C*h);
        y = matrix.F + Math.Min(0, matrix.B*w) + Math.Min(0, matrix.D*h);
        (w,h) = (Math.Abs(matrix.A*w) + Math.Abs(matrix.C*h), Math.Abs(matrix.B*w) + Math.Abs(matrix.D*h));
        return s with { Ctm = placed.Then(Matrix.Scale(1, -1)) };
    }

    readonly List<(Dict Parent, Dict? Popup, int Index, int PageNumber)> openNotes = [];

    void CheckNote(Dict parent, string type, int number, int index)
    {
        if (LayerUsage != "View" || type is "Popup" or "Widget" or "Watermark" or "Sound") return;
        var popup = file.Dictionary(parent.Get("Popup"));
        if (popup == null && type != "Text" && file.Resolve(parent.Get("Contents")) == null && file.Resolve(parent.Get("RC"))==null &&
            !file.NoteStates.ContainsKey((number,index))) return;
        if (!file.NoteStates.TryGetValue((number,index), out bool open))
            open = file.Resolve(popup?.Get("Open")) is true ||
                type == "Text" && file.Resolve(parent.Get("Open")) is true;
        if (open && (popup == null || Visible(popup.Get("OC")) && ((int)file.Num(popup.Get("F")) & 34) == 0))
            openNotes.Add((parent,popup,index,number));
    }

    // Popups are view overlays. The parent supplies text, author and
    // colour. Neither a popup's AP nor a popup action is ever used.
    void DisplayNotes(State state)
    {
        int budget=4_000_000;
        foreach (var (parent, popup, index, pageNumber) in openNotes)
        {
            if (file.Rectangle(parent.Get("Rect")) is not [_, _, var right, var top]) continue;
            double x, y, w, h;
            var map = page.Transform;
            if (file.Rectangle(popup?.Get("Rect")) is [var x1, var y1, var x2, var y2])
            {
                x = x1; y = y1; w = x2-x1; h = y2-y1;
                map = AnnotationTransform(map, (int)file.Num(popup?.Get("F")), "Popup", x, y2, ViewZoom);
            }
            else
            {
                var origin = new PdfPageCoordinates(map, 72).ToDevice(right, top);
                w = Math.Min(210 / ViewZoom, page.Width * .8);
                h = Math.Min(126 / ViewZoom, page.Height * .75);
                x = Math.Clamp(origin.X + 3 / ViewZoom, 0, page.Width-w);
                y = Math.Clamp(origin.Y, 0, page.Height-h);
                map = Matrix.Translate(x, y+h).Then(Matrix.Scale(1, -1));
                x = y = 0;
            }
            if (w < 4 || h < 4) continue;
            var note = LocalBox(state with { Ctm = map }, x, y, ref w, ref h, 0);
            uint accent = AnnotationColor(parent.Get("C"), 0xffffe678) ?? 0xffffe678;
            var layout = file.Threads(page.Page);
            // A Parent link explicitly overrides the popup's own text,
            // author and colour. Without it, supplied popup entries apply.
            var own = popup!=null && file.Resolve(popup.Get("Parent"))==null ? popup : null;
            if (own!=null && file.Resolve(own.Get("C"))!=null) accent = AnnotationColor(own.Get("C"),accent) ?? accent;
            var author = layout.Text(own!=null && file.Resolve(own.Get("T"))!=null ? own : parent,"T",ref budget);
            double band = Math.Min(author.Length == 0 ? 3 : 15, h * .35);
            Emit(note, new VectorPath(new(Rect(0,0,w,h), note.Ctm), 0xfffffbe6, new(0xff575044,1,0,0,10,[],0)));
            Emit(note, new VectorPath(new(Rect(.5,h-band,w-1,band-.5), note.Ctm), accent));
            var style = new LabelStyle(page.Resources, LabelFont("Helvetica"), 0) { Size = 10 };
            if (author.Length != 0)
            {
                bool light = (accent >> 16 & 255) * 299 + (accent >> 8 & 255) * 587 + (accent & 255) * 114 > 140000;
                DrawTextBox(note, style with { Color = light ? 0xff000000 : 0xffffffff }, author, 3, h-band, w-6, band);
            }
            var initial = own!=null && file.Resolve(own.Get("Contents"))!=null ? own : parent;
            if (!layout.HasReplies(index))
            {
                DrawTextBox(note, style, layout.Text(initial,"Contents",ref budget), 3, 2, w-6, h-band-4,
                    multiline: true, rich: initial.Get("RC"));
                continue;
            }

            // Do not leak hidden replies or any of their descendants into
            // the visible note. The extraction API exposes the stored tree.
            var body = new StringBuilder();
            bool Show(int position, Dict child) => Visible(child.Get("OC")) &&
                (file.DisplayFlags(child,pageNumber,position)&34)==0;
            foreach (var (position,depth) in layout.Walk(index,Show))
            {
                if (body.Length>=65_536) break;
                if (layout.Item(position) is not { } entry) continue;
                if (depth!=0)
                {
                    if (body.Length!=0) body.Append('\n');
                    var who=layout.Text(entry,"T",ref budget);
                    var review=layout.Text(entry,"State",ref budget);
                    if (who.Length!=0) body.Append(who).Append(": ");
                    if (review.Length!=0) body.Append('[').Append(review).Append("] ");
                }
                body.Append(layout.Content(depth==0 ? initial : entry,ref budget));
            }
            DrawTextBox(note, style, body.ToString(0,Math.Min(65_536,body.Length)), 3, 2, w-6, h-band-4, multiline: true);
        }
    }
}
