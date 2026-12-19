using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // ISO 32000-1, Table 225 and XFA 3.3, chapter 27. Parse a bounded set
    // of declarations. No stylesheet, URL, font file or script is loaded.
    readonly record struct LabelTab(double At,string Alignment,string Leader);
    static string[] StyleWords(string value) =>
        value.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries|StringSplitOptions.TrimEntries);

    static bool Measure(string arg,double em,out double value)
    {
        arg = arg.Trim().ToLowerInvariant();
        double unit = 1;
        if (arg.EndsWith('%')) { unit=em/100; arg=arg[..^1]; }
        else if (arg.Length > 2)
        {
            unit = arg[^2..] switch
            {
                "pt"=>1, "pc"=>12, "px"=>.75, "in"=>72, "cm"=>72/2.54,
                "mm"=>72/25.4, "em"=>em, "ex"=>em*.5, _=>0
            };
            if (unit!=0) arg=arg[..^2];
            else unit=1;
        }
        value = 0;
        if (!double.TryParse(arg,NumberStyles.Float,CultureInfo.InvariantCulture,out double n) ||
            !double.IsFinite(n) || Math.Abs(n*unit)>100_000) return false;
        value = n*unit;
        return true;
    }

    static uint RichColor(string value,uint old)
    {
        if (value.Length==7 && value[0]=='#' && uint.TryParse(value.AsSpan(1),NumberStyles.HexNumber,
            CultureInfo.InvariantCulture,out uint rgb)) return 0xff000000|rgb;
        if (value.Length==4 && value[0]=='#')
            return RichColor($"#{value[1]}{value[1]}{value[2]}{value[2]}{value[3]}{value[3]}",old);
        if (value.StartsWith("rgb(",StringComparison.Ordinal) && value.EndsWith(')'))
        {
            var parts=value[4..^1].Split(',');
            if (parts.Length!=3) return old;
            uint result=255;
            foreach (var raw in parts)
            {
                var s=raw.Trim();
                bool percentage=s.EndsWith('%');
                if (!double.TryParse(percentage ? s[..^1] : s,NumberStyles.Float,CultureInfo.InvariantCulture,
                        out double c) || !double.IsFinite(c)) return old;
                result=(result<<8) | (uint)Math.Round(Math.Clamp(percentage?c*255/100:c,0,255),MidpointRounding.AwayFromZero);
            }
            return result;
        }
        return value switch
        {
            "black"=>0xff000000, "white"=>0xffffffff, "red"=>0xffff0000, "blue"=>0xff0000ff,
            "green"=>0xff008000, "yellow"=>0xffffff00, "aqua"=>0xff00ffff, "fuchsia"=>0xffff00ff,
            "lime"=>0xff00ff00, "gray"=>0xff808080, "silver"=>0xffc0c0c0, "maroon"=>0xff800000,
            "teal"=>0xff008080, "navy"=>0xff000080, "olive"=>0xff808000, "purple"=>0xff800080, _=>old
        };
    }

    static LabelTab[] TabStops(string value,double size)
    {
        var words = StyleWords(value);
        var tabs = new List<LabelTab>();
        string alignment = "left", leader = "";
        foreach (var word in words)
        {
            if (word is "center" or "left" or "right" or "decimal" or "radix") alignment=word;
            else if (word.StartsWith("l(",StringComparison.Ordinal) && word.EndsWith(')'))
                leader=word[2..^1].Trim('\'','"');
            else if (Measure(word,size,out double at) && at>=0)
            {
                tabs.Add(new(at,alignment,leader));
                alignment="left"; leader="";
            }
            if (tabs.Count == 128) break;
        }
        return tabs.OrderBy(t=>t.At).ToArray();
    }

    LabelStyle Styled(LabelStyle parent,string tag,string css)
    {
        if (css.Length>65536) throw new InvalidDataException("PDF rich text style limit.");
        var style=parent with { };
        if (tag is "strong" or "b") (style.Bold,style.Weight)=(true,700);
        if (tag is "em" or "i") style.Italic=true;
        if (tag=="u") style.Underline=true;
        if (tag is "s" or "strike") style.Strike=true;
        if (tag is "sub" or "sup")
        {
            double shift=tag=="sup" ? .31 : -.15;
            if (style.Size>0) { style.Rise+=shift*style.Size; style.Size*=.66; }
            else { style.RelativeRise+=shift*style.RelativeSize; style.RelativeSize*=.66; }
        }
        double em=style.FaceSize(12);
        void Size(string raw)
        {
            if (!Measure(raw,em,out double size) || size is <=0 or >10000) return;
            style.Size=em=size;
        }
        void Leading(string raw)
        {
            style.RelativeLeading=0;
            if (raw=="normal") style.Leading=0;
            else if (double.TryParse(raw,NumberStyles.Float,CultureInfo.InvariantCulture,out double ratio) && ratio is >0 and <=100)
                (style.RelativeLeading,style.Leading)=(ratio,0);
            else if (Measure(raw,em,out double leading) && leading>=0) style.Leading=leading;
        }
        void Family(string raw)
        {
            var names=FontNames(raw);
            if (names.Length>0) style.Families=names;
        }
        void Weight(string value)
        {
            style.Weight = value switch
            {
                "bold" => 700, "normal" => 400,
                "bolder" => parent.Weight < 400 ? 400 : parent.Weight < 600 ? 700 : 900,
                "lighter" => parent.Weight < 600 ? 100 : parent.Weight < 800 ? 400 : 700,
                [>= '1' and <= '9', '0', '0'] => (value[0] - '0') * 100,
                _ => style.Weight
            };
            style.Bold=style.Weight>=600;
        }
        foreach (var decl in RichParts(css,';'))
        {
            int k=decl.IndexOf(':');
            if (k<0) continue;
            string key=decl[..k].Trim().ToLowerInvariant(), raw=decl[(k+1)..].Trim(), value=raw.ToLowerInvariant();
            if (value=="inherit") continue;
            switch (key)
            {
                case "text-align": style=style with { Align=value switch { "center"=>1,"right" or "end"=>2,"justify"=>3,_=>0 } }; break;
                case "font-size": Size(value); break;
                case "font-weight": Weight(value); break;
                case "font-variant": style.SmallCaps=value=="small-caps"; break;
                case "font-family": Family(raw); break;
                case "font-style": style.Italic=value is "italic" or "oblique"; break;
                case "font":
                {
                    var words=StyleWords(raw);
                    style.Bold=style.Italic=style.SmallCaps=false;
                    style.Weight=400;
                    style.Stretch=1;
                    for (int i=0;i<words.Length;i++)
                    {
                        var token=words[i].ToLowerInvariant();
                        if (token is "italic" or "oblique") style.Italic=true;
                        else if (token=="small-caps") style.SmallCaps=true;
                        else if (token is "bold" or "bolder" or "lighter" || token.Length==3 && token.EndsWith("00",StringComparison.Ordinal)) Weight(token);
                        else if (token is not ("normal" or "small-caps"))
                        {
                            var parts=token.Split('/',2);
                            if (Measure(parts[0],em,out _))
                            {
                                Size(parts[0]);
                                if (parts.Length==2) Leading(parts[1]);
                                i++;
                            }
                            Family(string.Join(' ',words.Skip(i)));
                            break;
                        }
                    }
                    break;
                }
                case "color": style.Color=RichColor(value,style.Color); break;
                case "text-decoration":
                {
                    var words=StyleWords(value);
                    style.Strike=words.Contains("line-through");
                    style.DoubleLine=words.Contains("double");
                    style.WordLine=words.Contains("word");
                    style.Underline=style.DoubleLine || style.WordLine || words.Contains("underline");
                    break;
                }
                case "font-stretch":
                    style.Stretch=value switch
                    {
                        "ultra-condensed"=>.5, "extra-condensed"=>.625, "condensed"=>.75, "semi-condensed"=>.875,
                        "semi-expanded"=>1.125, "expanded"=>1.25, "extra-expanded"=>1.5, "ultra-expanded"=>2, _=>1
                    };
                    break;
                case "vertical-align":
                    if (Measure(value,em,out double raise)) style.Rise=parent.Rise+raise;
                    else if (value=="baseline") style.Rise=parent.Rise;
                    else if (value is "sub" or "super") style.Rise=parent.Rise+em*(value=="super" ? .31 : -.15);
                    break;
                case "kerning-mode": style.PairKern=value=="pair"; break;
                case "line-height": Leading(value); break;
                case "letter-spacing":
                    style.RelativeSpacing=style.CharSpace=0;
                    if (value.EndsWith("em",StringComparison.Ordinal) && Measure(value,1,out double rel))
                        style.RelativeSpacing=rel;
                    else if (Measure(value,em,out double spacing)) style.CharSpace=spacing;
                    break;
                case "xfa-font-horizontal-scale" or "xfa-font-vertical-scale":
                    if (value.EndsWith('%') && Measure(value,1,out double scale) && scale is >=.01 and <=100)
                    {
                        if (key=="xfa-font-horizontal-scale") style.Horizontal=scale;
                        else style.Vertical=scale;
                    }
                    break;
                case "tab-stops" or "tab-stop" or "xfa-tab-stops": style.Tabs=TabStops(value,em); break;
                case "tab-interval":
                    if (Measure(value,em,out double interval) && interval>0) style.TabInterval=interval;
                    break;
                case "margin":
                {
                    var words=StyleWords(value);
                    if (words.Length is <1 or >4) break;
                    var m=words.Select(word=>Measure(word,em,out double n)?n:0).ToArray();
                    style.Before=m[0]; style.Right=m.Length>1?m[1]:m[0];
                    style.After=m.Length>2?m[2]:m[0]; style.Left=m.Length>3?m[3]:style.Right;
                    break;
                }
                case "margin-left": if (Measure(value,em,out double left)) style.Left=left; break;
                case "margin-right": if (Measure(value,em,out double right)) style.Right=right; break;
                case "margin-top": if (Measure(value,em,out double top)) style.Before=top; break;
                case "margin-bottom": if (Measure(value,em,out double bottom)) style.After=bottom; break;
                case "text-indent": if (Measure(value,em,out double indent)) style.Indent=indent; break;
                case "white-space": style.PreserveSpaces=value is "pre" or "pre-wrap"; break;
                case "xfa-spacerun": style.PreserveSpaces=value is "yes" or "true"; break;
                case "list-style-type": style.ListStyle=value; break;
            }
        }
        if (style.Weight!=parent.Weight || style.SmallCaps!=parent.SmallCaps || style.Stretch!=parent.Stretch ||
            style.Bold!=parent.Bold || style.Italic!=parent.Italic || style.Families!=parent.Families)
        {
            var fonts=RichFaces(style);
            style=style with { Font=fonts[0], Alternatives=fonts[1..] };
        }
        return style;
    }
}
