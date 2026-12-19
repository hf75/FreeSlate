using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    static State LocalBox(State s, double x, double y, ref double w, ref double h, int angle)
    {
        s = Clip(s, [new(Rect(x, y, w, h), s.Ctm)]);
        var m = ((angle % 360 + 360) % 360) switch
        {
            90 => new Matrix(0, 1, -1, 0, w, 0),
            180 => new Matrix(-1, 0, 0, -1, w, h),
            270 => new Matrix(0, -1, 1, 0, 0, h),
            _ => Matrix.Identity
        };
        s = s with { Ctm = s.Ctm.Then(Matrix.Translate(x, y)).Then(m) };
        if (m.A == 0) (w, h) = (h, w);
        return s;
    }

    // ISO 32000-1, 12.7.4. Draw the current field value without running form actions.
    void Widget(Dict d, Dict? acro, State s, string kind, int flags, string value, double x, double y, double w, double h)
    {
        if (savedPart == WidgetPart.Live) file.Warnings.Add("Synthesized widget appearance");
        var mk = file.Dictionary(d.Get("MK"));
        s = LocalBox(s, x, y, ref w, ref h, (int)file.Num(mk?.Get("R")));
        var border = Border(d, AnnotationColor(mk?.Get("BC")));
        var background = AnnotationColor(mk?.Get("BG"));
        var style = AppearanceStyle(d, acro);
        if (d.WidgetEdit?.Color is uint color) style = style with { Color = color };
        bool push = kind == "Btn" && (flags & (1 << 16)) != 0;
        bool radio = kind == "Btn" && !push && (flags & (1 << 15)) != 0;
        double line = border?.Width ?? 0;
        double pad = FramePadding(d,line);
        if (savedPart != WidgetPart.Value) DrawFrame(s, d, 0, 0, w, h, background, border, radio);
        if (savedPart == WidgetPart.Frame && kind != "Tx") return;
        // FB may use the full outer rectangle, even across a thick
        // border. Clip the icon to its final slot inside PushButton.
        if (push)
        {
            PushButton(mk,s,w,h,pad,style);
            return;
        }
        if (w <= 2 * pad || h <= 2 * pad) return;
        s = Clip(s, [new(Rect(pad, pad, w - 2 * pad, h - 2 * pad), s.Ctm)]);
        switch (kind)
        {
            case "Btn":
                var stored = file.Resolve(d.Get("AS")) as string;
                string state = stored ?? value;
                if (state == "Off" || state.Length == 0 && stored == null && Inherited(d,"V") is not string) break;
                // With no AS, V may refer to another widget's on state.
                if (stored == null && file.Dictionary(file.Dictionary(d.Get("AP"))?.Get("N")) is { Stream: null } normal)
                {
                    if (file.Dictionary(normal.Get(state))?.Stream == null) break;
                }
                else if (radio && stored == null && file.FieldParent(d) is { } parent)
                {
                    var kids = file.Array(parent.Get("Kids"));
                    int index = Array.FindIndex(kids, a => file.Dictionary(a) == d);
                    var export = file.Array(Inherited(d, "Opt")).ElementAtOrDefault(index);
                    if (export != null ? file.Text(export) != value : kids.Length > 1 && index.ToString(System.Globalization.CultureInfo.InvariantCulture) != value)
                        break;
                }
                double size = Math.Min(w, h) - 2 * pad;
                var m = s.Ctm.Then(Matrix.Translate((w - size) / 2, (h - size) / 2)).Then(Matrix.Scale(size, size));
                // Common ZapfDingbats captions in MK/CA. Default to the field's conventional mark.
                var mark = file.Text(mk?.Get("CA"));
                string path = mark switch
                {
                    "8" => "M.1 .2L.2 .1L.5 .4L.8 .1L.9 .2L.6 .5L.9 .8L.8 .9L.5 .6L.2 .9L.1 .8L.4 .5Z",
                    "u" => "M.5 .1L.9 .5L.5 .9L.1 .5Z",
                    "n" => Rect(.15, .15, .7, .7),
                    "H" => "M.5 .94L.6 .64L.94 .64L.67 .44L.78 .1L.5 .3L.22 .1L.33 .44L.06 .64L.4 .64Z",
                    "l" => Oval(.2, .2, .6, .6),
                    _ when radio => Oval(.23, .23, .54, .54),
                    _ => "M.05 .5L.16 .61L.37 .38L.84 .9L.95 .79L.37 .14Z"
                };
                Emit(s, new VectorPath(new(path, m), style.Color));
                break;
            case "Tx":
                int comb = CombCells(d,flags);
                if (comb > 0 && border != null && savedPart != WidgetPart.Value)
                {
                    for (int i = 1; i < comb; i++)
                        Emit(s, new VectorPath(new($"M{N(i * w / comb)} 0V{N(h)}", s.Ctm), null, border));
                }
                if (savedPart == WidgetPart.Frame) return;
                FieldTextBox(s,d,style,value,w,h,pad,flags,comb,RichField(flags) ? file.TerminalAttribute(d,"RV") : null);
                break;
            case "Ch":
                Choice(d, s, style, flags, value, pad, w - pad * 2, h - pad * 2);
                break;
            case "Sig":
                if (Inherited(d, "V") != null) file.Warnings.Add("Signature field without appearance");
                break;
            default:
                file.Warnings.Add("Unknown widget field type");
                break;
        }
    }

    void PushButton(Dict? mk, State s, double w, double h, double pad, LabelStyle style)
    {
        var caption = file.Text(mk?.Get("CA"));
        var icon = file.Dictionary(mk?.Get("I"));
        int placement = (int)file.Num(mk?.Get("TP"));
        if (placement is <0 or >6) placement=0;
        var fit = file.Dictionary(mk?.Get("IF")) ?? new();
        if (file.Resolve(fit.Get("FB")) is true) pad = 0;
        double x = pad, y = pad;
        w -= pad * 2; h -= pad * 2;
        if (w<=0 || h<=0) return;
        double tx = x, ty = y, tw = w, th = h;
        if (icon != null && placement != 0)
        {
            if (caption.Length > 0 && placement is 2 or 3)
            {
                th = Math.Min(h / 2, (style.Size > 0 ? style.Size : 12) * 1.3);
                h -= th;
                if (placement == 2) y += th;
                else ty += h;
            }
            if (caption.Length > 0 && placement is 4 or 5)
            {
                double size=style.Size>0?style.Size:Math.Min(12,h*.8);
                double natural=2;
                foreach (var rune in caption.EnumerateRunes())
                {
                    if (++operations>8_000_000) throw new InvalidDataException("PDF button caption limit.");
                    natural+=Math.Abs((style.Font.FromUnicode(rune,style.Editing).Width*size+style.CharSpace)*style.XScale);
                    if (natural>=w*.75) break;
                }
                tw = Math.Min(w*.75,natural+2);
                w -= tw;
                if (placement == 4) tx += w;
                else x += tw;
            }
            var clipped=Clip(s, [new(Rect(x, y, w, h), s.Ctm)]);
            if (savedPart==WidgetPart.Live)
                PlaceAppearance(clipped,icon,x,y,w,h,style.Resources,fit);
            else
            {
                var m=MatrixOf(file.Numbers(icon.Get("Matrix")));
                if (!file.ValidAppearanceForm(icon) || Math.Abs(m.A*m.D-m.B*m.C)<1e-12 ||
                    AppearanceMap(icon,x,y,w,h,fit) is not { } at || !double.IsFinite(at.A+at.B+at.C+at.D+at.E+at.F))
                    throw new InvalidDataException("Invalid FDF button icon geometry.");
                Emit(clipped,new SavedIcon(s.Ctm.Then(at),file.ReferenceTo(icon)));
            }
        }
        if (caption.Length > 0 && placement != 1)
            DrawTextBox(s, style with { Align = 1 }, caption, tx + 1, ty, tw - 2, th);
    }

    void Choice(Dict d, State s, LabelStyle style, int flags, string value, double pad, double w, double h)
    {
        var choices = file.Array(Inherited(d, "Opt"));
        bool combo = (flags & (1 << 17)) != 0;
        if (choices.Length == 0)
        {
            DrawTextBox(s, style, value, pad + 2, pad, w - 4, h, !combo);
            return;
        }
        var raw = Inherited(d,"V");
        // An absent PDF value may already have been resolved from the
        // linked XFA dataset. Match its export before choosing a display label.
        string[] values = raw == null ? value.Length == 0 ? [] : [value] :
            (raw as object?[] ?? [raw]).Select(file.Text).ToArray();
        var items = ChoiceItems.Read(file,choices);
        var indices = (d.WidgetEdit?.Indices ?? items.Match(values,file.Numbers(file.TerminalAttribute(d,"I")))).ToHashSet();
        int start = combo ? 0 : Math.Clamp((int)file.Num(file.TerminalAttribute(d, "TI")), 0, choices.Length - 1);
        var normal = style.Size > 0 ? style : style with { Size = Math.Min(12, h * .8) };
        LabelStyle Item(int index,LabelStyle basis)
        {
            if (d.ChoiceAppearance is not { } styles || index>=styles.Length || styles[index] is not { } program)
                return basis;
            return FormatLabel(basis with { Paint=basis.Paint?.Saved() },program);
        }
        double y=pad+h;
        for (int i = start; i < choices.Length; i++)
        {
            if (++operations > 8_000_000) throw new InvalidDataException("PDF choice option limit.");
            string label = items.Labels[i];
            bool selected = indices.Contains(i);
            if (combo)
            {
                if (!selected) continue;
                value = label;
                style=Item(i,style);
                break;
            }
            var item=Item(i,normal);
            if (item.Size==0) item=item with { Size=normal.Size };
            double row=item.Size*1.2;
            y-=row;
            if (y + row <= pad) break;
            if (selected) Emit(s, new VectorPath(new(Rect(pad, y, w, row), s.Ctm), 0xff003399));
            DrawTextBox(s, selected ? item with { Color = 0xffffffff } : item, label, pad + 2, y, w - 4, row);
        }
        if (combo) DrawTextBox(s, style, d.WidgetEdit?.Formatted ?? value, pad + 2, pad, w - 4, h);
    }
}
