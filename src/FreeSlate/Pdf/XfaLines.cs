using System.Globalization;
using System.Text;
using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Match the horizontal advances and word opportunities used by DrawTextBox.
    // Preserve the original value on every annotation. A fragment affects
    // drawing only and never becomes the submitted or stored field value.
    internal string[] XfaLines(XElement node,string content,double width)
    {
        if (width <= 0 || content.Length == 0) return [content];
        string text = content.ReplaceLineEndings("\n");
        var style = XfaStyle(node);
        var offsets = new List<int>();
        var units = new List<(double Advance,bool Space,bool Break)>();
        int i = 0,cluster = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            if (++operations > 8_000_000) throw new InvalidDataException("XFA text layout limit.");
            offsets.Add(i);
            if (rune.Value == '\n') units.Add((0,false,true));
            else
            {
                var glyph = LabelLetter(style,Rune.IsControl(rune) ? new Rune(' ') : rune);
                if (style.CharSpace != 0)
                {
                    if (i >= cluster) cluster = i+StringInfo.GetNextTextElementLength(text,i);
                    glyph = glyph with { ClusterStart = i+rune.Utf16SequenceLength >= cluster };
                }
                units.Add((glyph.Horizontal(style.Size),glyph.Letter.Space,false));
            }
            i += rune.Utf16SequenceLength;
        }
        offsets.Add(text.Length);
        var result = new List<string>();
        int start = 0;
        while (start < units.Count)
        {
            int stop = start, wrap = -1;
            double extent = 0;
            while (stop < units.Count && !units[stop].Break)
            {
                var glyph = units[stop];
                if (stop > start && extent+glyph.Advance > width+1e-6)
                {
                    if (wrap >= start) stop = wrap+1;
                    break;
                }
                extent += glyph.Advance;
                if (glyph.Space) wrap = stop;
                stop++;
            }
            result.Add(text[offsets[start]..offsets[stop]]);
            start = stop < units.Count && units[stop].Break ? stop+1 : stop;
        }
        if (text.EndsWith('\n')) result.Add("");
        return result.ToArray();
    }
}

sealed partial class XfaLayout
{
    double TextHeight(Part part,string value,double inner)
    {
        var node = part.Source;
        var control = part.Instance.Control;
        var para = Child(node,"para");
        var cap = Child(node,"caption");
        bool draw = node.Name.LocalName == "draw";
        bool wrap = draw && Attr(para,"vAlign") is not ("middle" or "bottom") ||
            part.Instance.Kind == "textEdit" && Attr(control,"multiLine") == "1" || value.Contains('\n');
        var inset = Insets(control);
        var m = Insets(node);
        double line = Length(para,"lineHeight");
        if (line <= 0) line = 1.2*FontSize(node);
        double extra = inset.T+inset.B;
        double width = inner-inset.L-inset.R;
        if (cap != null && !Hidden(cap) && !draw)
        {
            if (Attr(cap,"placement") is "top" or "bottom") extra += Length(cap,"reserve",1.2*FontSize(node));
            else if (Attr(cap,"placement") != "inline") width -= Length(cap,"reserve",inner/3);
        }
        int count = 1+value.Count(c => c == '\n');
        if (wrap && width > 0 && node.Attribute("h") == null && !part.Instance.Private &&
            (Value(node)?.Name.LocalName is null or "text" || part.Bound != null) &&
            (draw || part.Instance.Kind == "textEdit" && Child(control,"comb") == null))
        {
            var lines = metrics.XfaLines(node,value,width);
            count = lines.Length;
            if (count > 1 && Attr(Child(node,"keep"),"intact") is not ("contentArea" or "pageArea"))
            {
                part.Lines = lines;
                part.LineHeight = line;
                part.LineExtra = extra+m.T+m.B;
            }
        }
        return count*line+extra;
    }

    bool ContinueText(Part part,double x)
    {
        if (part.Lines is not { } lines || cursor+part.H <= Available+.001 || !part.Instance.DisplayVisible) return false;
        int offset = 0;
        var para = Child(part.Source,"para");
        int orphans = Math.Clamp(Number(para,"orphans",1),1,lines.Length);
        int widows = Math.Clamp(Number(para,"widows",1),1,lines.Length);
        while (offset < lines.Length)
        {
            int Capacity() => (int)Math.Clamp(Math.Floor((Available-cursor-part.LineExtra+.001)/part.LineHeight),0,lines.Length);
            int room = Capacity(), remaining = lines.Length-offset;
            if (cursor > 0 && (room == 0 || offset == 0 && room < orphans))
            {
                Spill();
                room = Capacity();
            }
            if (room < 1) throw new InvalidDataException("XFA line does not fit in the text area.");
            int n = Math.Min(room,remaining);
            if (n < remaining && remaining-n < widows && remaining-widows >= orphans) n = remaining-widows;
            double extent = n*part.LineHeight+part.LineExtra;
            var fragment = string.Join('\n',lines,offset,n);
            pages[^1].Boxes.Add(new(part.Source,part.Bound,left+x,top+cursor,part.W,extent,Instance:part.Instance,
                Fragment:fragment));
            cursor += extent;
            offset += n;
            if (offset < lines.Length) Spill();
        }
        return true;
    }
}
