using Avalonia;
using Avalonia.Media;

namespace FreeSlate.Viewer;

// Only page numbers, geometry and annotation indices pass to the two views.
// Never insert the supplied fragment, the extracted word or a URI in script.
internal sealed record PdfFragmentMark(int Page, PdfViewBox? Box, int? AnnotationIndex = null);

internal sealed class PdfOpenFragment
{
    internal List<PdfViewTarget> Destinations { get; } = [];
    internal List<PdfFragmentMark> Marks { get; } = [];
    internal string? Notice { get; private set; }

    internal static PdfOpenFragment Read(PdfDocument doc, string fragment, int page,
        IReadOnlyList<PdfAnnotationArea>[] map)
    {
        const string unresolved = "Ein Teil des PDF-Verweises konnte nicht aufgelöst werden.";
        try
        {
            var result = new PdfOpenFragment();
            var notes = new List<PdfAnnotationArea>();
            int remaining = 4096;
            foreach (var step in doc.OpeningFragment(fragment,page))
            {
                if (step.Parameter is "ef" or "fdf")
                {
                    result.Notice = "Dateianhänge und Formulardaten werden beim Öffnen nicht automatisch geladen.";
                    continue;
                }
                if (!step.Resolved)
                {
                    result.Notice ??= unresolved;
                    continue;
                }
                if (step.Target != null) result.Destinations.Add(step.Target);
                int number = step.Page ?? page;
                if (step.Highlight is { } area)
                    result.Marks.Add(new(number,area));
                if (step.MatchStart is int start && step.MatchLength is int length)
                {
                    var cells = doc.TextAreas(number,start,length);
                    if (cells.Count > remaining)
                        throw new InvalidDataException("PDF selection size limit.");
                    remaining -= cells.Count;
                    foreach (var box in cells) result.Marks.Add(new(number,box));
                    if (cells.Count > 0)
                    {
                        var first = cells[0];
                        result.Destinations.Add(new(number,"XYZ",Math.Max(0,first.Left-30),Math.Max(0,first.Top-30)));
                    }
                    else result.Notice ??= "Der Suchtreffer hat keine sichtbare Textfläche.";
                }
                if (step.AnnotationIndex is int index)
                {
                    var note = map[number-1].FirstOrDefault(a => a.Index==index);
                    if (note == null)
                    {
                        result.Notice ??= unresolved;
                        continue;
                    }
                    result.Marks.Add(new(number,null,index));
                    result.Destinations.Add(new(number,"XYZ",Math.Max(0,note.Left-30),Math.Max(0,note.Top-30)));
                    if (note.Subtype is not ("Popup" or "Widget" or "Watermark" or "Sound")) notes.Add(note);
                }
            }
            foreach (var note in notes) doc.SetAnnotationNote(note.Page,note.Index,true);
            return result;
        }
        catch (Exception ex) when (ex is InvalidDataException or ArgumentException or FormatException or
                                      NotSupportedException or UnauthorizedAccessException or InvalidOperationException)
        {
            return new() { Notice = "Der PDF-Verweis konnte nicht angewendet werden." };
        }
    }
}

sealed partial class ScenesView
{
    internal IReadOnlyList<PdfFragmentMark> FragmentMarks { get; set; } = [];
    internal PdfViewBox? FragmentBox(PdfFragmentMark mark)
    {
        if (mark.Box is { } box) return box;
        if (mark.AnnotationIndex is not int index || FindArea(new(mark.Page,index)) is not { } a) return null;
        return new(a.Left,a.Top,a.Right-a.Left,a.Bottom-a.Top);
    }

    static readonly IBrush HighlightBrush = new SolidColorBrush(Color.FromArgb(110,255,190,0));
    void DrawFragment(DrawingContext context, Rect viewport)
    {
        double scale = factor*PxPerPt;
        foreach (var mark in FragmentMarks)
        {
            if (mark.Page < 1 || mark.Page > rows.Count) continue;
            var page = PageBounds(rows[mark.Page-1]);
            if (!page.Intersects(viewport) || FragmentBox(mark) is not { } box) continue;
            double x = Math.Max(0,box.Left), y = Math.Max(0,box.Top);
            double right = Math.Min(page.Width/scale,box.Left+box.Width);
            double bottom = Math.Min(page.Height/scale,box.Top+box.Height);
            if (right > x && bottom > y)
                context.FillRectangle(HighlightBrush,new Rect(page.X+x*scale,page.Y+y*scale,(right-x)*scale,(bottom-y)*scale));
        }
    }
}
