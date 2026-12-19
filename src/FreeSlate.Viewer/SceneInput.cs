using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;

namespace FreeSlate.Viewer;

sealed partial class ScenesView
{
    internal event Action<PdfAnnotationInput,PdfAnnotationRef?>? AnnotationInput;
    internal event Action<double>? PdfScaleChanged;
    internal event Action<int,int[]>? PdfViewportChanged;
    internal void NotifyPdfViewport()
    {
        if (pdfAreas != null && pdfAreas.Length > 0) PdfViewportChanged?.Invoke(Current(),VisiblePageNumbers());
    }
    internal PdfPointerPosition? ReleasePosition { get; private set; }

    PdfPointerPosition? AnnotationPosition(PdfAnnotationRef? annotation,Point point)
    {
        if (annotation is not { } target || target.Page <= 0 || target.Page > rows.Count) return null;
        var bounds = PageBounds(rows[target.Page-1]);
        return new((point.X - bounds.X) / (factor * PxPerPt), (point.Y - bounds.Y) / (factor * PxPerPt));
    }
    IReadOnlyList<PdfAnnotationArea>[]? pdfAreas;
    PdfAnnotationRef? overAnnotation, heldAnnotation, focusedAnnotation;

    internal void SetPdfAreas(IReadOnlyList<PdfAnnotationArea>[]? areas, bool reset)
    {
        pdfAreas = areas;
        if (reset) overAnnotation = heldAnnotation = focusedAnnotation = null;
        else
        {
            if (FindArea(overAnnotation) == null) overAnnotation = null;
            if (FindArea(focusedAnnotation) == null) focusedAnnotation = null;
        }
    }

    PdfAnnotationArea? FindArea(PdfAnnotationRef? target) =>
        pdfAreas != null && target is { } a && a.Page > 0 && a.Page <= pdfAreas.Length
            ? pdfAreas[a.Page-1].FirstOrDefault(t => t.Index == a.Index) : null;

    internal PdfAnnotationRef? AnnotationAt(Point point)
    {
        if (pdfAreas == null) return null;
        foreach (var row in rows)
        {
            if (row.Index >= pdfAreas.Length) continue;
            var bounds = PageBounds(row);
            if (!bounds.Contains(point)) continue;
            double x = (point.X - bounds.X) / (factor * PxPerPt);
            double y = (point.Y - bounds.Y) / (factor * PxPerPt);
            var areas = pdfAreas[row.Index];
            for (int j = areas.Count - 1; j >= 0; j--)
                if (areas[j].Contains(x,y)) return new(row.Index+1,areas[j].Index);
        }
        return null;
    }

    void OverAnnotation(PdfAnnotationRef? hit)
    {
        if (overAnnotation == hit) return;
        overAnnotation = hit;
        AnnotationInput?.Invoke(PdfAnnotationInput.Move, hit);
    }

    protected override void OnPointerExited(PointerEventArgs e)
    {
        base.OnPointerExited(e);
        OverAnnotation(null);
    }

    protected override void OnPointerCaptureLost(PointerCaptureLostEventArgs e)
    {
        base.OnPointerCaptureLost(e);
        if (heldAnnotation == null) return;
        heldAnnotation = overAnnotation = null;
        AnnotationInput?.Invoke(PdfAnnotationInput.Cancel,null);
    }

    void BlurAnnotation()
    {
        if (focusedAnnotation == null) return;
        focusedAnnotation = null;
        AnnotationInput?.Invoke(PdfAnnotationInput.Blur,null);
    }

    protected override void OnLostFocus(FocusChangedEventArgs e)
    {
        base.OnLostFocus(e);
        BlurAnnotation();
    }

    // Traverse in the page's declared Tabs order. Allow focus to leave
    // this control at either end instead of trapping Tab inside the PDF.
    internal bool AnnotationKey(Key key, KeyModifiers modifiers)
    {
        if (pdfAreas == null || modifiers is not (KeyModifiers.None or KeyModifiers.Shift)) return false;
        if (key is Key.Enter or Key.Space && focusedAnnotation != null)
        {
            AnnotationInput?.Invoke(PdfAnnotationInput.Activate,focusedAnnotation);
            return true;
        }
        if (key == Key.Escape && focusedAnnotation != null)
        {
            BlurAnnotation();
            return true;
        }
        if (key != Key.Tab || pdfAreas.Length == 0) return false;
        var from = FindArea(focusedAnnotation);
        int start = (from?.Page ?? Math.Clamp(Current(),1,pdfAreas.Length))-1;
        int step = modifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1;
        for (int i = start; i >= 0 && i < pdfAreas.Length; i += step)
        {
            var candidates = pdfAreas[i].Where(a => from == null || i != start ||
                (a.TabIndex-from.TabIndex)*step > 0);
            if (candidates.MinBy(a => step*a.TabIndex) is not { } next) continue;
            focusedAnnotation = new(next.Page,next.Index);
            var page = PageBounds(rows[i]);
            double s = factor * PxPerPt;
            this.BringIntoView(new Rect(page.X+s*next.Left, page.Y+s*next.Top,
                s*(next.Right-next.Left), s*(next.Bottom-next.Top)).Inflate(4));
            AnnotationInput?.Invoke(PdfAnnotationInput.Focus,focusedAnnotation);
            return true;
        }
        BlurAnnotation();
        return false;
    }
}
