using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    enum WidgetPart { Live, Frame, Value, All }
    WidgetPart savedPart;
    sealed record SavedIcon(Matrix At,Reference Form) : VectorMark;
    sealed record SavedLetter(Matrix At,PdfFont Font,PdfFont.Letter Glyph,double Size,int Mode,
        uint Fill,uint Stroke,double Width,LabelPaint? Paint) : VectorMark;

    // 12.7.3.3 and 12.7.4.3. A replacement has its own indirect Form XObject.
    // The old appearance can still be in use by another widget, or signed.
    internal Reference SaveAppearance(ObjectPlan objects, Dict d, Dict acro, PdfFormField field,
        Dict? existing = null,string? buttonState = null)
    {
        if (file.Rectangle(d.Get("Rect")) is not [var x,var y,var x2,var y2])
            throw new InvalidDataException("A saved PDF widget needs a rectangle.");
        double w = x2-x,h = y2-y;
        if (w <= 0 || h <= 0 || w+h > 2_000_000) throw new InvalidDataException("Invalid PDF widget rectangle.");
        bool rich = field.Type == "Tx" && (field.Flags & (1 << 25)) != 0;
        if (rich || existing?.Stream == null || existing.Get("F") != null ||
            file.Rectangle(existing.Get("BBox")).Length != 4) existing = null;
        var defaults = file.Dictionary(acro.Get("DR"));
        var prior = file.Dictionary(existing?.Get("Resources"));
        var resources = ObjectPlan.Copy(prior);
        var fontsHere = ObjectPlan.Copy(file.Dictionary(prior?.Get("Font")));
        if (file.Dictionary(defaults?.Get("Font")) is { } dr)
            foreach (var (key,entry) in dr) fontsHere.TryAdd(key,entry);
        var writing = new WidgetFonts(file,objects,fontsHere);
        var paint = new SavedPaint(file,resources);
        var appearance = ObjectPlan.Copy(existing,"Length","DL","Filter","DecodeParms","F","FFilter","FDecodeParms");
        appearance["Type"] = "XObject";
        appearance["Subtype"] = "Form";
        appearance["Resources"] = resources;
        if (existing == null) appearance["BBox"] = new object[] { 0,0,w,h };
        if (buttonState != null)
        {
            d = ObjectPlan.Copy(d);
            d["AS"] = buttonState;
        }
        var value = buttonState ?? d.WidgetEdit?.Formatted ?? string.Join("\n",d.WidgetEdit?.Values ?? []);
        byte[] Draw(WidgetPart part,Matrix matrix)
        {
            var marks = new List<VectorMark>();
            savedPart = part;
            try { Widget(d,acro,new State(matrix,marks),field.Type,field.Flags,value,0,0,w,h); }
            finally { savedPart = WidgetPart.Live; }
            if (!marks.Exists(Paints)) return "\n"u8.ToArray();
            var body = new StringBuilder("\nq\n");
            PaintSaved(marks,body,writing,paint);
            body.Append("Q\n");
            return Encoding.ASCII.GetBytes(body.ToString());
        }

        using var buffer = new MemoryStream();
        if (field.Type is "Btn" or "Sig" || rich)
            buffer.Write(Draw(WidgetPart.All,Matrix.Identity));
        else if (existing == null)
        {
            buffer.Write(Draw(WidgetPart.Frame,Matrix.Identity));
            buffer.Write("/Tx BMC"u8);
            buffer.Write(Draw(WidgetPart.Value,Matrix.Identity));
            buffer.Write("EMC\n"u8);
        }
        else
        {
            var old = file.Decode(existing);
            if (old.Length > 16_777_216) throw new InvalidDataException("PDF widget appearance limit.");
            var placement = Placement(existing,w,h);
            var segments = VariableRuns(old,resources,placement);
            if (segments.Count == 0)
            {
                buffer.Write("q\n"u8);
                buffer.Write(old);
                buffer.Write("\nQ\n/Tx BMC"u8);
                buffer.Write(Draw(WidgetPart.Value,placement.Invert()));
                buffer.Write("EMC\n"u8);
            }
            else
            {
                int at = 0;
                foreach (var (start,end,current) in segments)
                {
                    buffer.Write(old.AsSpan(at,start-at));
                    if (at == 0) buffer.Write(Draw(WidgetPart.Value,current.Invert()));
                    else buffer.WriteByte(10);
                    at = end;
                }
                buffer.Write(old.AsSpan(at));
            }
        }
        if (fontsHere.Count != 0) resources["Font"] = fontsHere;
        writing.Finish();
        appearance.Stream = PdfFile.Deflated(buffer.ToArray());
        appearance["Filter"] = "FlateDecode";
        return objects.Add(appearance);
    }

    // 14.6.3. A clip around nothing would make a clipping sequence of the marked content.
    static bool Paints(VectorMark mark) => mark is VectorGroup group ? group.Children.Exists(Paints) : mark is not VectorLink;

    static void PaintSaved(List<VectorMark> marks,StringBuilder b,WidgetFonts fonts,SavedPaint paint)
    {
        foreach (var mark in marks)
        {
            if (!Paints(mark)) continue;
            if (b.Length > 16_777_216) throw new InvalidDataException("PDF widget content limit.");
            switch (mark)
            {
                case SavedIcon icon:
                    b.Append("q\n").Append(WidgetPath.Transform(icon.At)).Append(" cm\n")
                        .Append(paint.Icon(icon.Form)).Append(" Do\nQ\n");
                    break;
                case SavedLetter letter:
                    var (face,code) = fonts.Encode(letter.Font,letter.Glyph);
                    b.Append("q\n");
                    paint.Write(b,letter);
                    b.Append(WidgetPath.N(letter.Width)).Append(" w\nBT\n").Append(face).Append(' ')
                        .Append(WidgetPath.N(letter.Size)).Append(" Tf\n").Append(letter.Mode).Append(" Tr\n")
                        .Append("0 Tc 0 Tw 100 Tz 0 Ts\n").Append(WidgetPath.Transform(letter.At))
                        .Append(" Tm\n<").Append(code).Append("> Tj\nET\nQ\n");
                    break;
                case VectorPath path:
                    b.Append("q\n").Append(WidgetPath.Transform(path.Shape.Transform)).Append(" cm\n");
                    if (path.Fill is uint color) b.Append(WidgetPath.Color(color)).Append(" rg\n");
                    if (path.Stroke is { } pen)
                    {
                        b.Append(WidgetPath.Color(pen.Color)).Append(" RG\n").Append(WidgetPath.N(pen.Width)).Append(" w\n")
                            .Append(pen.Cap).Append(" J\n").Append(pen.Join).Append(" j\n").Append(WidgetPath.N(pen.Miter))
                            .Append(" M\n[").Append(string.Join(" ",pen.Dash.Select(WidgetPath.N))).Append("] ")
                            .Append(WidgetPath.N(pen.Offset)).Append(" d\n");
                    }
                    WidgetPath.Emit(b,path.Shape.Data,Matrix.Identity);
                    b.Append(path.Stroke == null ? "f" : path.Fill == null ? "S" : "B");
                    if (path.Shape.EvenOdd && path.Fill != null) b.Append('*');
                    b.Append("\nQ\n");
                    break;
                case VectorGroup group:
                    b.Append("q\n");
                    if (group.Clip is { Count:>0 } clip)
                    {
                        foreach (var shape in clip) WidgetPath.Emit(b,shape.Data,shape.Transform);
                        b.Append(clip[0].EvenOdd ? "W* n\n" : "W n\n");
                    }
                    PaintSaved(group.Children,b,fonts,paint);
                    b.Append("Q\n");
                    break;
                default: throw new InvalidDataException("Unsupported PDF widget appearance.");
            }
        }
    }

    Matrix Placement(Dict form,double w,double h)
    {
        var box = file.Rectangle(form.Get("BBox"));
        var m = MatrixOf(file.Numbers(form.Get("Matrix")));
        double ax = m.A*(box[2]-box[0]),bx = m.C*(box[3]-box[1]);
        double ay = m.B*(box[2]-box[0]),by = m.D*(box[3]-box[1]);
        double left = m.A*box[0]+m.C*box[1]+m.E+Math.Min(0,ax)+Math.Min(0,bx);
        double bottom = m.B*box[0]+m.D*box[1]+m.F+Math.Min(0,ay)+Math.Min(0,by);
        double dx = Math.Abs(ax)+Math.Abs(bx),dy = Math.Abs(ay)+Math.Abs(by);
        if (dx == 0 || dy == 0 || Math.Abs(m.A*m.D-m.B*m.C)<1e-12)
            throw new InvalidDataException("Singular PDF appearance placement.");
        return Matrix.Scale(w/dx,h/dy).Then(Matrix.Translate(-left,-bottom)).Then(m);
    }

    List<(int Start,int End,Matrix Current)> VariableRuns(byte[] bytes,Dict resources,Matrix placement)
    {
        var lex = new Lexer(bytes);
        var results = new List<(int,int,Matrix)>();
        var graphics = new Stack<Matrix>();
        var args = new List<object?>();
        int depth = 0,variable = -1,start = 0;
        var current = placement;
        while (true)
        {
            lex.Skip();
            if (lex.Peek == -1) break;
            if (++operations > 8_000_000 || args.Count > 65536 || graphics.Count > 128 || depth > 128)
                throw lex.Error("PDF widget program limit");
            int offset = lex.Position;
            var raw = lex.Read(false);
            if (raw is not Keyword keyword) { args.Add(raw); continue; }
            switch (keyword.Value)
            {
                case "BI": Inline(lex,resources); break;
                case "BMC" or "BDC":
                    if (variable == -1 && args.FirstOrDefault() is "Tx")
                    {
                        start = lex.Position;
                        variable = depth;
                    }
                    depth++;
                    break;
                case "EMC":
                    if (--depth < 0) throw lex.Error("Unmatched PDF appearance EMC");
                    if (depth == variable)
                    {
                        if (Math.Abs(current.A*current.D-current.B*current.C)<1e-12)
                            throw lex.Error("Singular PDF variable text placement");
                        results.Add((start,offset,current));
                        variable = -1;
                    }
                    break;
                case "q" when variable == -1: graphics.Push(current); break;
                case "Q" when variable == -1:
                    if (!graphics.TryPop(out current)) throw lex.Error("Unbalanced PDF widget state");
                    break;
                case "cm" when variable == -1 && args is [double a,double b,double c,double d,double e,double f]:
                    current = current.Then(new(a,b,c,d,e,f));
                    break;
            }
            args.Clear();
        }
        if (depth != 0 || graphics.Count != 0) throw lex.Error("Unclosed PDF appearance state");
        return results;
    }
}
