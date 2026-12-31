using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

// 12.5.6.4, .11, .12, .15 and .16. Use our own small, font-independent
// silhouettes for standard icon names. A stored AP still has precedence.
sealed partial class Interpreter
{
    const string ParagraphMark = "M8 2V7C1 7 1 16 8 16H15V14H13V2H11V14H10V2Z";

    internal static string StampLabel(string name) => name switch
    {
        "AsIs" => "AS IS",
        "NotApproved" => "NOT APPROVED",
        "NotForPublicRelease" => "NOT FOR PUBLIC RELEASE",
        "ForComment" => "FOR COMMENT",
        "TopSecret" => "TOP SECRET",
        "ForPublicRelease" => "FOR PUBLIC RELEASE",
        _ => name.ToUpperInvariant()
    };

    void AnnotationIcon(State s, string type, string name, uint? color, double x, double y, double w, double h)
    {
        double size = Math.Min(18, Math.Min(w, h));
        var icon = s.Ctm.Then(Matrix.Translate(x, y + h - size)).Then(Matrix.Scale(size / 18, size / 18));
        uint black = (color ?? 0xff000000) & 0xff000000;
        var outline = new VectorPen(black, 1, 1, 1, 10, [], 0);
        void Draw(string path) => Emit(s, new VectorPath(new(path, icon), color, outline));
        void Stroke(string path, double width = 1) =>
            Emit(s, new VectorPath(new(path, icon), null, outline with { Width = width }));
        void Fill(string path) => Emit(s, new VectorPath(new(path, icon), black));
        switch (type, name)
        {
            case ("Sound", "Mic"):
                Draw("M6 9V14C6 18 12 18 12 14V9C12 5 6 5 6 9Z");
                Stroke("M4 10V9C4 2 14 2 14 9V10M9 4V1M5 1H13M6 12H8M10 12H12", 1.4);
                break;
            case ("Sound", _):
                Draw("M1 6V12H5L10 16V2L5 6Z");
                Stroke("M12 12C14 11 14 7 12 6M14 15C18 12 18 6 14 3", 1.5);
                break;
            case ("FileAttachment", "Graph"):
                Draw("M2 3H5V9H2ZM7 3H10V16H7ZM12 3H15V12H12Z");
                Stroke("M1 1H17");
                break;
            case ("FileAttachment", "Paperclip"):
                const string clip = "M4 11V5C4 .2 14 .2 14 5V14C14 18 7 18 7 14V5C7 3 11 3 11 5V13";
                Stroke(clip, 2.4);
                Emit(s, new VectorPath(new(clip, icon), null, outline with { Width = 1, Color = color ?? black }));
                break;
            case ("FileAttachment", "Tag"):
                Draw("M1 8L10 17H17V10L8 1Z");
                Fill(Oval(11.5, 11.5, 3, 3));
                Stroke("M4 8L9 3M6 10L11 5");
                break;
            case ("FileAttachment", _):
                Draw("M10 17L17 10L15 9L14 10L10 6V3L3 10H6L10 14L9 15Z");
                Stroke("M6.5 6.5L1 1M10 14L14 10M6 10L10 6", 1.3);
                break;
            case ("Text", "Comment"):
                Draw("M1 13C1 17 17 17 17 13V8C17 5 12 5 8 5L4 1V5Q1 5 1 8Z");
                Stroke("M4 12H14M4 9H12");
                break;
            case ("Text", "Key"):
                Draw("M8 9C5 16 15 20 17 13C18 9 15 6 11 7L5 1H1V5H3V7H5Z");
                Fill(Oval(12, 12, 2.5, 2.5));
                break;
            case ("Text", "Help"):
                Draw(Oval(1, 1, 16, 16));
                Stroke("M6 12C6 16 13 16 12 12C12 10 9 10 9 8V7", 1.7);
                Fill(Oval(8, 3, 2, 2));
                break;
            case ("Text", "Paragraph") or ("Text", "NewParagraph"):
                Draw(ParagraphMark);
                if (name == "NewParagraph") Stroke("M1 5H6M3.5 2.5V7.5", 1.5);
                break;
            case ("Text", "Insert"):
                Draw("M1 2L9 16L17 2L9 9Z");
                break;
            default:
                Draw("M1 1V17H17V6L12 1ZM12 1V6H17");
                Stroke("M4 13H14M4 10H14M4 7H9");
                break;
        }
    }

    void Caret(State s, Dict d, uint? color, double x, double y, double w, double h, double outerTop)
    {
        if (file.Name(d.Get("Sy")) == "P")
        {
            double space = outerTop - y - h;
            if (space <= 0) h -= space = h * .55;
            double size = Math.Min(w, space);
            var position = s.Ctm.Then(Matrix.Translate(x + (w - size) / 2, y + h)).Then(Matrix.Scale(size / 18, size / 18));
            Emit(s, new VectorPath(new(ParagraphMark, position), color));
        }
        Emit(s, new VectorPath(new($"M{N(x)} {N(y)}l{N(w / 2)} {N(h)}l{N(w / 2)} {N(-h)}l{N(-w / 2)} {N(h * .5)}Z", s.Ctm), color));
    }
}
