using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Rendering;
using X = FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    static uint XfaColor(XElement? node, uint fallback = 0xff000000)
    {
        string color = X.Attr(X.Child(node, "color"), "value");
        if (color.Length is 0 or > 64) return fallback;
        var rgb = color.Split(',');
        if (rgb.Length != 3) return fallback;
        uint result = 255;
        foreach (var channel in rgb)
        {
            if (!byte.TryParse(channel, NumberStyles.Integer, CultureInfo.InvariantCulture, out byte value)) return fallback;
            result = (result << 8) | value;
        }
        return result;
    }

    void XfaShape(State s, XElement? shape, double x, double y, double w, double h, bool round = false)
    {
        if (shape == null || !X.Visible(shape) || w < 0 || h < 0) return;
        var fill = X.Child(shape, "fill");
        uint? interior = fill != null && X.Visible(fill) ? XfaColor(fill, 0xffffffff) : null;
        static VectorPen? Edge(XElement? edge)
        {
            double weight = X.Length(edge, "thickness", .5);
            if (!X.Visible(edge) || weight <= 0) return null;
            double[] dash = X.Attr(edge, "stroke") switch
            {
                "dashed" => [3 * weight, 2 * weight], "dotted" => [weight, 2 * weight],
                "dashDot" => [3 * weight, 2 * weight, weight, 2 * weight], _ => []
            };
            return new(XfaColor(edge), weight, 0, 0, 10, dash, 0);
        }
        var edges = shape.Elements().Where(e => e.Name.LocalName == "edge").Take(4).ToArray();
        var stroke = Edge(edges.FirstOrDefault());
        string path;
        if (shape.Name.LocalName == "line")
        {
            path = X.Attr(shape, "slope") == "/" ? $"M{N(x)} {N(y)}l{N(w)} {N(h)}" : $"M{N(x)} {N(y + h)}l{N(w)} {N(-h)}";
            interior = null;
        }
        else if (round || shape.Name.LocalName == "arc") path = Oval(x, y, w, h);
        else
        {
            path = Rect(x, y, w, h);
            if (edges.Length > 1)
            {
                if (interior != null) Emit(s, new VectorPath(new(path, s.Ctm), interior));
                (double X, double Y)[] corners = [(x, y + h), (x + w, y + h), (x + w, y), (x, y)];
                for (int i = 0; i < 4; i++)
                {
                    if (Edge(edges[Math.Min(i, edges.Length - 1)]) is not { } pen) continue;
                    var a = corners[i];
                    var b = corners[(i + 1) % 4];
                    Emit(s, new VectorPath(new($"M{N(a.X)} {N(a.Y)}L{N(b.X)} {N(b.Y)}", s.Ctm), null, pen));
                }
                return;
            }
        }
        if (interior != null || stroke != null) Emit(s, new VectorPath(new(path, s.Ctm), interior, stroke));
    }

    static string XfaText(XElement? value) => value?.Name.LocalName switch
    {
        "text" or "date" or "time" or "dateTime" or "float" or "integer" or "decimal" or "boolean" => value.Value,
        "exData" when !value.HasElements && X.Attr(value, "contentType") is "" or "text/plain" => value.Value,
        _ => ""
    };

    LabelStyle XfaStyle(XElement source)
    {
        var font = X.Child(source, "font");
        var para = X.Child(source, "para");
        bool bold = X.Attr(font, "weight") == "bold", italic = X.Attr(font, "posture") == "italic";
        int align = X.Attr(para, "hAlign") switch { "center" => 1, "right" => 2, _ => 0 };
        return new LabelStyle(page.Resources, LabelFont(X.Attr(font, "typeface"), bold, italic), align)
        {
            Bold = bold, Italic = italic, Color = XfaColor(X.Child(font, "fill")),
            Underline = X.Number(font, "underline") > 0, Strike = X.Number(font, "lineThrough") > 0,
            Size = X.FontSize(source), Leading = X.Length(para, "lineHeight"),
            CharSpace = X.Length(font, "letterSpacing")
        };
    }

    void XfaLabel(State s, XElement source, string? bound, double x, double y, double w, double h, XElement? control = null)
    {
        var value = X.Value(source);
        string text = bound ?? XfaText(value);
        string? html = null;
        if (bound == null && value?.Name.LocalName == "exData" && X.Attr(value, "contentType") == "text/html")
            html = value.Elements().FirstOrDefault()?.ToString(SaveOptions.DisableFormatting) ?? value.Value;
        if (text == "" && html == null || w <= 0 || h <= 0 || text.Length > 64000 || html?.Length > 256000) return;
        var style = XfaStyle(source);
        var para = X.Child(source,"para");
        int comb = Math.Clamp(X.Number(X.Child(control, "comb"), "numberOfCells"), 0, 64000);
        bool multiline = comb == 0 && (text.Contains('\n') || html != null || X.Attr(control, "multiLine") == "1"
            || source.Name.LocalName == "draw" && X.Attr(para, "vAlign") is not ("middle" or "bottom"));
        if (!multiline && X.Attr(para, "vAlign") == "bottom") h = Math.Min(h, 1.2 * style.Size);
        if (!multiline && X.Attr(para, "vAlign") == "top")
        {
            double top = y + h;
            h = Math.Min(h, 1.2 * style.Size);
            y = top - h;
        }
        DrawTextBox(s, style, text, x, y, w, h, multiline, comb, html);
    }

    void XfaCheck(State s, XElement node, XElement control, string value, double x, double y, double w, double h)
    {
        double size = Math.Min(X.Length(control, "size", 10), Math.Min(w, h));
        if (size <= 0) return;
        x += (w - size) / 2;
        y += (h - size) / 2;
        bool round = X.Attr(control, "shape") == "round";
        if (X.Child(control, "border") is { } border) XfaShape(s, border, x, y, size, size, round);
        else
        {
            string path = round ? Oval(x, y, size, size) : Rect(x, y, size, size);
            Emit(s, new VectorPath(new(path, s.Ctm), null, new(0xff000000, .5, 0, 0, 10, [], 0)));
        }
        string on = X.Child(node, "items")?.Elements().FirstOrDefault()?.Value ?? "1";
        if (value == "" || value != on && !(on == "1" && value == "true")) return;
        var m = s.Ctm.Then(Matrix.Translate(x, y)).Then(Matrix.Scale(size, size));
        var mark = X.Attr(control, "mark") switch
        {
            "circle" => Oval(.16, .16, .68, .68), "square" => Rect(.15, .15, .7, .7),
            "cross" => "M.1 .2L.2 .1L.5 .4L.8 .1L.9 .2L.6 .5L.9 .8L.8 .9L.5 .6L.2 .9L.1 .8L.4 .5Z",
            _ when round => Oval(.2, .2, .6, .6),
            _ => "M.05 .5L.16 .61L.37 .38L.84 .9L.95 .79L.37 .14Z"
        };
        Emit(s, new VectorPath(new(mark, m), XfaColor(X.Child(X.Child(node, "font"), "fill"))));
    }

    void DrawXfaChoice(State s,XfaBox box,XElement control,string value,double x,double y,double w,double h)
    {
        if (w <= 0 || h <= 0) return;
        var source = box.Source;
        var sets = source.Elements().Where(e => e.Name.LocalName == "items").Take(2).ToArray();
        int n = sets.Length == 1 || sets.Length > 0 && X.Attr(sets[0],"save") == "1" ? 0 : 1;
        string[] labels = box.Instance?.Choices?.Labels ??
            sets.ElementAtOrDefault(sets.Length-1-n)?.Elements().Select(e => e.Value).ToArray() ?? [];
        string[] exports = box.Instance?.Choices?.Exports ??
            sets.ElementAtOrDefault(n)?.Elements().Select(e => e.Value).ToArray() ?? [];
        if (labels.Length != exports.Length) labels = exports;
        if (X.Attr(control,"open") is not ("always" or "multiSelect") || labels.Length == 0)
        {
            int index = Array.IndexOf(exports,value);
            XfaLabel(s,source,index < 0 ? value : labels[index],x,y,w,h,control);
            return;
        }
        var values = value.ReplaceLineEndings("\n").Split('\n').ToHashSet(StringComparer.Ordinal);
        double row = Math.Max(1,X.Length(X.Child(source,"para"),"lineHeight",X.FontSize(source)*1.2));
        int rows = Math.Max(1,(int)Math.Floor(h/row));
        int selected = Array.FindIndex(exports,values.Contains);
        int start = selected >= rows ? selected-rows+1 : 0;
        var clip = Clip(s,[new(Rect(x,y,w,h),s.Ctm)]);
        for (int i = start; i < Math.Min(labels.Length,start+rows); i++)
        {
            if (++operations > 8_000_000) throw new InvalidDataException("XFA choice rendering limit.");
            double bottom = y+h-row*(1+i-start);
            if (values.Contains(exports[i])) Emit(clip,new VectorPath(new(Rect(x,bottom,w,row),s.Ctm),0xffbdd8f2));
            XfaLabel(clip,source,labels[i],x,bottom,w,row,control);
        }
    }

    void DrawXfa(State root, XfaSheet sheet,int number)
    {
        foreach (var box in sheet.Boxes)
        {
            var node = box.Source;
            double x = box.X, y = sheet.Height - box.Y - box.H, w = box.W, h = box.H;
            var s = root;
            int angle = X.Number(node, "rotate");
            if (angle % 90 == 0 && angle % 360 != 0 && w > 0 && h > 0)
            {
                s = LocalBox(s, x, y, ref w, ref h, angle);
                x = y = 0;
            }
            XfaShape(s, X.Child(node, "border"), x, y, w, h);
            var m = X.Insets(node);
            x += m.L; y += m.B; w -= m.L + m.R; h -= m.T + m.B;
            var value = X.Value(node);
            if (node.Name.LocalName == "draw")
            {
                if (box.Picture != null) DrawXfaImage(s, node, box.Picture, x, y, w, h);
                else if (value?.Name.LocalName is "rectangle" or "line" or "arc") XfaShape(s, value, x, y, w, h);
                else if (value?.Name.LocalName != "image") XfaLabel(s, node, box.Fragment ?? box.Bound, x, y, w, h);
                continue;
            }
            if (node.Name.LocalName != "field" || w <= 0 || h <= 0) continue;
            var ui = X.Child(node, "ui");
            var control = ui?.Elements().FirstOrDefault(e => e.Name.LocalName is not ("picture" or "extras"));
            string kind = control?.Name.LocalName ?? "textEdit";
            if (X.Child(node, "caption") is { } caption && !X.Hidden(caption))
            {
                string placement = X.Attr(caption, "placement");
                bool vertical = placement is "top" or "bottom", inline = placement == "inline" || kind == "button";
                double extent = vertical ? h : w;
                double reserve = Math.Clamp(X.Length(caption, "reserve", vertical ? X.FontSize(caption) * 1.2 : w / 3), 0, extent);
                double cx = x, cy = y, cw = w, ch = h;
                if (!inline)
                {
                    if (vertical)
                    {
                        h -= reserve;
                        ch = reserve;
                        if (placement == "top") cy += h; else y += reserve;
                    }
                    else
                    {
                        w -= reserve;
                        cw = reserve;
                        if (placement == "right") cx += w; else x += reserve;
                    }
                }
                if (X.Visible(caption)) XfaLabel(s, caption, null, cx, cy, cw, ch);
            }
            bool password = box.Instance?.Private == true || X.Child(ui, "passwordEdit") != null;
            bool image = XfaPicture.Applies(node);
            string current = password || image ? "" : box.Bound ?? XfaText(value);
            string name = box.Instance?.Path ?? X.Attr(node,"name");
            if (name != "") annotations.Add(new("Widget", "", null, name, password || image ? null : current));
            if (kind == "checkButton" && control != null)
            {
                XfaCheck(s, node, control, current, x, y, w, h);
                continue;
            }
            XfaShape(s, X.Child(control, "border"), x, y, w, h);
            if (password || kind is "button" or "signature") continue;
            var margin = X.Insets(control);
            if (kind == "barcode" && control != null)
            {
                DrawXfaBarcode(s, node, control, current, x + margin.L, y + margin.B,
                    w - margin.L - margin.R, h - margin.T - margin.B);
                continue;
            }
            if (image)
            {
                if (box.Picture != null) DrawXfaImage(s, node, box.Picture, x + margin.L, y + margin.B,
                    w - margin.L - margin.R, h - margin.T - margin.B);
                continue;
            }
            if (kind == "choiceList" && control != null)
            {
                DrawXfaChoice(s,box,control,current,x+margin.L,y+margin.B,w-margin.L-margin.R,h-margin.T-margin.B);
                continue;
            }
            string? display = box.Fragment ?? box.Bound;
            XfaLabel(s, node, display, x + margin.L, y + margin.B, w - margin.L - margin.R, h - margin.T - margin.B, control);
        }
        if (LayerUsage != "View") return;
        if (file.KeyboardFocus && file.Focus is { } focus && focus.Page == number &&
            sheet.Boxes.ElementAtOrDefault(focus.Index) is { } target)
        {
            double line = Math.Min(Math.Min(target.W,target.H)/2,1.3/ViewZoom);
            if (line > 0) Emit(root,new VectorPath(new(Rect(target.X+line,sheet.Height-target.Y-target.H+line,
                target.W-2*line,target.H-2*line),root.Ctm),null,new(0xff146ee6,line,0,0,10,[line*3,line*2],0)));
        }
        if (file.Pressed is { } down && down == file.Hover && down.Page == number &&
            sheet.Boxes.ElementAtOrDefault(down.Index) is { } area)
            Emit(root with { Blend = "difference" },new VectorPath(new(Rect(area.X,sheet.Height-area.Y-area.H,
                area.W,area.H),root.Ctm),0xffffffff));
    }
}
