using System.Globalization;
using System.Text;
using System.Xml;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    sealed record LabelStyle(Dict Resources, PdfFont Font, int Align)
    {
        public uint Color = 0xff000000, Stroke = 0xff000000;
        public double Size, Leading, WordSpace, CharSpace, Scale = 1, Rise, Width = 1;
        public int Mode;
        public bool Editing;
        public LabelPaint? Paint;
        public bool Bold, Italic, Underline, Strike, DoubleLine, WordLine, PairKern, PreserveSpaces;
        public double Left, Right, Before, After, Indent, Horizontal = 1, Vertical = 1, Stretch = 1, TabInterval = 36;
        public double RelativeSize = 1, RelativeRise, RelativeLeading, RelativeSpacing;
        public RichFamily[] Families = [];
        public int Weight = 400;
        public bool SmallCaps;
        public PdfFont[] Alternatives = [];
        public string? Href, ListStyle;
        public LabelTab[] Tabs = [];
        public double FaceSize(double auto) => Size > 0 ? Size : auto * RelativeSize;
        public double BaselineShift(double auto) => Rise + auto * RelativeRise;
        public double XScale => Scale * Horizontal * Stretch;
        public Matrix Transform = Matrix.Identity;
    }

    readonly Dictionary<string, Dict> labelFonts = [];
    PdfFont LabelFont(string family, bool bold = false, bool italic = false)
    {
        string name = family.ToLowerInvariant() switch
        {
            "cour" or "courier" or "courier new" or "courier std" or "monospace" => "Courier",
            "tiro" or "times" or "times-roman" or "times new roman" or "serif" => "Times",
            "zadb" or "zapfdingbats" => "ZapfDingbats",
            "symbol" => "Symbol",
            _ => "Helvetica"
        };
        if ((bold || italic) && name is not ("Symbol" or "ZapfDingbats"))
            name += "-" + (bold ? "Bold" : "") + (italic ? name == "Times" ? "Italic" : "Oblique" : "");
        else if (name == "Times") name = "Times-Roman";
        if (!labelFonts.TryGetValue(name, out var font))
            labelFonts[name] = font = new() { ["BaseFont"] = name, ["Encoding"] = "WinAnsiEncoding" };
        return Font(font, appearanceDefault:true);
    }

    // 12.7.3.3: DA is a list of formatting operators. Never execute it as page content.
    LabelStyle AppearanceStyle(Dict d, Dict? acro, bool editing = false)
    {
        // A free-text DA uses the document's default font namespace even
        // though the annotation is not itself an interactive field.
        var defaults=acro ?? (file.Name(d.Get("Subtype")) is "FreeText" or "Redact"
            ? file.Dictionary(file.Catalog.Get("AcroForm")) : null);
        var resources = file.Dictionary(Inherited(d, "DR")) ?? file.Dictionary(defaults?.Get("DR")) ?? page.Resources;
        int align = (int)file.Num(Inherited(d, "Q") ?? acro?.Get("Q"));
        var style = new LabelStyle(resources, LabelFont("Helvetica"), align)
            { Editing=editing || d.WidgetEdit!=null || savedPart!=WidgetPart.Live };
        if ((Inherited(d, "DA") ?? file.Resolve(acro?.Get("DA"))) is not byte[] data) return style;
        return FormatLabel(style,data);
    }

    LabelStyle FormatLabel(LabelStyle style,byte[] data)
    {
        var resources=style.Resources;
        if (data.Length > 65536) throw new InvalidDataException("PDF default appearance limit.");
        var lex = new Lexer(data);
        var args = new List<object?>();
        var saved = new Stack<LabelStyle>();
        double D(int i) => file.Num(args.ElementAtOrDefault(i));
        try
        {
            while (true)
            {
                lex.Skip();
                if (lex.Peek == -1) return style;
                var operand = lex.Read(false);
                if (operand is not Keyword keyword)
                {
                    if (args.Count > 64) throw lex.Error("Too many default appearance operands");
                    args.Add(operand);
                    continue;
                }
                switch (keyword.Value)
                {
                    case "Tf" when args is [string key, double size]:
                        var font = Resource(resources, "Font", key) as Dict ?? Resource(page.Resources, "Font", key) as Dict;
                        style = style with { Font = font != null ? ValueFont(font,style.Editing) : LabelFont(key) };
                        style.Size = Math.Abs(size);
                        break;
                    case "q":
                        if (saved.Count>=4096) throw lex.Error("PDF default appearance stack limit");
                        saved.Push(style);
                        style=style with { Paint=style.Paint?.Saved() };
                        break;
                    case "Q" when saved.TryPop(out var previous):
                        // The text matrix is not part of the graphics state.
                        style=previous with { Transform=style.Transform };
                        break;
                    case "gs" when args is [string stateName] && Resource(resources,"ExtGState",stateName) is Dict settings:
                        style=LabelSettings(style,settings);
                        break;
                    case "g" or "G" or "rg" or "RG" or "k" or "K" or "cs" or "CS" or "sc" or "SC" or "scn" or "SCN":
                        LabelColor(style,keyword.Value,args);
                        break;
                    case "j" or "J" or "M" or "i" when args is [double number]:
                        (style.Paint ??= new()).Parameters[keyword.Value switch
                            { "j"=>"LJ", "J"=>"LC", "M"=>"ML", _=>"FL" }]=number;
                        break;
                    case "d" when args is [object?[] lengths,double offset]:
                        (style.Paint ??= new()).Parameters["D"]=new object[] { lengths,offset };
                        break;
                    case "ri" when args is [string intentName]:
                        (style.Paint ??= new()).Parameters["RI"]=intentName;
                        break;
                    case "w": style.Width = Math.Max(0, D(0)); break;
                    case "TL": style.Leading = D(0); break;
                    case "Tc": style.CharSpace = D(0); break;
                    case "Tw": style.WordSpace = D(0); break;
                    case "Tz": style.Scale = D(0) / 100; break;
                    case "Ts": style.Rise = D(0); break;
                    case "Tr": style.Mode = (int)D(0) & 3; break;
                    case "Tm": style.Transform = new(D(0), D(1), D(2), D(3), 0, 0); break;
                }
                args.Clear();
            }
        }
        catch (InvalidDataException)
        {
            file.Warnings.Add("Malformed default appearance");
            return style;
        }
    }

    sealed class ListCounter(string style,int start)
    {
        int next=start;
        public string Next(string? itemStyle)
        {
            int n=next++;
            string s=itemStyle ?? style;
            if (s=="none") return "";
            if (s is "square" or "circle" or "disc")
                return s switch { "square" => "\u25aa ", "circle" => "\u25cb ", _ => "\u2022 " };
            if (n is >0 and <4000 && s is "lower-roman" or "upper-roman")
            {
                string roman="";
                foreach (var (amount,symbol) in new (int,string)[] { (1000,"M"),(900,"CM"),(500,"D"),(400,"CD"),
                    (100,"C"),(90,"XC"),(50,"L"),(40,"XL"),(10,"X"),(9,"IX"),(5,"V"),(4,"IV"),(1,"I") })
                    while (n>=amount) { roman+=symbol; n-=amount; }
                return (s=="lower-roman" ? roman.ToLowerInvariant() : roman)+". ";
            }
            if (n>0 && s is "lower-alpha" or "upper-alpha" or "lower-latin" or "upper-latin")
            {
                string tag="";
                for (;n>0;n/=26) { n--; tag=(char)('A'+n%26)+tag; }
                return (s.StartsWith("lower",StringComparison.Ordinal) ? tag.ToLowerInvariant() : tag)+". ";
            }
            return n.ToString(s=="decimal-leading-zero"?"00":"0",CultureInfo.InvariantCulture)+". ";
        }
    }

    // Only inline XHTML and private style attributes reach the display
    // list. Preserve a paragraph separator separately from a hard break.
    List<(LabelStyle Style, string Value)> RichText(LabelStyle style, object? source, string fallback)
    {
        var resolved=file.Resolve(source);
        if (resolved==null) return [(style,fallback)];
        var initial=style;
        try
        {
            var settings=new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null, MaxCharactersInDocument=2_000_000, CloseInput=true
            };
            using var reader=resolved is Dict stream
                ? XmlReader.Create(new MemoryStream(file.Decode(stream),writable:false),settings)
                : XmlReader.Create(new StringReader(file.Text(resolved).TrimStart('\ufeff')),settings);
            var runs=new List<(LabelStyle,string)>();
            var stack=new Stack<LabelStyle>();
            var lists=new Stack<ListCounter>();
            bool space=false, start=true;
            void EmitText(string text)
            {
                if (text.Length==0) return;
                runs.Add((style,text));
                start=false;
            }
            void Break(bool paragraph)
            {
                runs.Add((style,paragraph?"\u2029":"\n"));
                space=false;
                start=true;
            }
            void Text(string content)
            {
                if (style.PreserveSpaces) { EmitText(content); return; }
                var buffer=new StringBuilder();
                foreach (char c in content)
                {
                    if (c is ' ' or '\n' or '\r' or '\t')
                    {
                        space=!start;
                        continue;
                    }
                    if (space) buffer.Append(' ');
                    space=start=false;
                    buffer.Append(c);
                }
                EmitText(buffer.ToString());
            }
            while (reader.ReadState!=ReadState.EndOfFile)
            {
                if (reader.ReadState==ReadState.Initial && !reader.Read()) break;
                if (reader.Depth>64 || runs.Count>100_000 || ++operations>8_000_000)
                    throw new InvalidDataException("PDF rich text complexity limit.");
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                    {
                        string tag=reader.LocalName.ToLowerInvariant();
                        if (reader.NamespaceURI is not ("" or "http://www.w3.org/1999/xhtml") ||
                            tag is not ("html" or "body" or "p" or "div" or "span" or "br" or "li" or "ol" or "ul" or
                                "a" or "b" or "strong" or "i" or "em" or "sub" or "sup" or "u" or "s" or "strike"))
                        {
                            reader.Skip();
                            continue;
                        }
                        if (tag=="br") { Break(false); reader.Skip(); continue; }
                        if (tag is "li" or "p" or "div" && !start) Break(true);
                        var parent=style;
                        string css=reader.GetAttribute("style") ?? "";
                        style=Styled(style,tag,css);
                        if (reader.XmlSpace==XmlSpace.Preserve) style.PreserveSpaces=true;
                        if (tag=="a" && reader.GetAttribute("href") is { Length:>0 and <=4096 } href &&
                            !href.Any(char.IsControl) && Uri.TryCreate(href,UriKind.Absolute,out var uri) &&
                            uri.Scheme is "http" or "https" or "mailto") style.Href=uri.AbsoluteUri;
                        if (tag=="span" && css.Contains("xfa-tab-count",StringComparison.OrdinalIgnoreCase))
                            foreach (var decl in css.Split(';'))
                            {
                                int split=decl.IndexOf(':');
                                if (split>0 && decl[..split].Trim().Equals("xfa-tab-count",StringComparison.OrdinalIgnoreCase) &&
                                    int.TryParse(decl.AsSpan(split+1),NumberStyles.Integer,CultureInfo.InvariantCulture,out int count)
                                    && count is >0 and <=256)
                                {
                                    EmitText(new string('\t',count));
                                    space=false;
                                    break;
                                }
                            }
                        if (tag is "ol" or "ul" && !reader.IsEmptyElement)
                        {
                            int number=int.TryParse(reader.GetAttribute("start"),NumberStyles.Integer,CultureInfo.InvariantCulture,
                                out int n) && n is >0 and <=1_000_000 ? n : 1;
                            var marker=reader.GetAttribute("type") switch
                            {
                                "a"=>"lower-alpha","A"=>"upper-alpha","i"=>"lower-roman","I"=>"upper-roman",
                                "1"=>"decimal", "circle"=>"circle","square"=>"square",_=>tag=="ol"?"decimal":"disc"
                            };
                            lists.Push(new(style.ListStyle ?? marker,number));
                            style.ListStyle=null;
                            style.Left+=style.FaceSize(12)*1.5;
                        }
                        if (tag=="li" && lists.TryPeek(out var list))
                        {
                            style.Indent=-style.FaceSize(12)*1.5;
                            EmitText(list.Next(style.ListStyle));
                        }
                        if (!reader.IsEmptyElement) stack.Push(parent);
                        else
                        {
                            if (tag is "li" or "p") Break(true);
                            style=parent;
                        }
                        break;
                    }
                    case XmlNodeType.EndElement:
                        string name=reader.LocalName.ToLowerInvariant();
                        if (name is "p" or "li" or "div") Break(true);
                        if (name is "ol" or "ul" && lists.Count>0) lists.Pop();
                        style=stack.Pop();
                        break;
                    case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace:
                        Text(reader.Value);
                        break;
                }
                if (!reader.Read()) break;
            }
            if (runs.Count>0 && runs[^1].Item2=="\u2029") runs.RemoveAt(runs.Count-1);
            if (runs.Count>0) return runs;
        }
        catch (XmlException) { file.Warnings.Add("Malformed rich text; using plain text"); }
        return [(initial,fallback)];
    }

    readonly record struct LabelGlyph(LabelStyle Style,PdfFont.Letter Letter,bool Break = false,
        bool Paragraph = false,bool Tab = false,double Kern = 0,bool ClusterStart = true)
    {
        public double Size(double auto) => Style.FaceSize(auto);
        public double Advance(double auto) => ((Letter.Width+Kern)*Size(auto)+
            (ClusterStart ? Style.CharSpace+Style.RelativeSpacing*Size(auto) : 0)+
            (Letter.Space ? Style.WordSpace : 0))*Style.XScale;
        public double Horizontal(double auto) => Advance(auto)*Style.Transform.A;
    }

    static LabelGlyph LabelLetter(LabelStyle run,Rune c)
    {
        var g=run.Font.FromUnicode(c,run.Editing);
        if (g.Id==0 && g.Procedure==null && !Rune.IsWhiteSpace(c))
            foreach (var alternative in run.Alternatives)
            {
                var other=alternative.FromUnicode(c,run.Editing);
                if (other.Id!=0 || other.Procedure!=null)
                {
                    run=run with { Font=alternative };
                    g=other;
                    break;
                }
            }
        return new(run,g);
    }

    bool DrawTextBox(State s, LabelStyle style, string value, double x, double y, double w, double h,
        bool multiline = false, int comb = 0, object? rich = null, string css = "", Action<double>? beforeCaption = null,
        bool measure = false)
    {
        if (w<=0 || h<=0) return value.Length == 0;
        if (css.Length>0) style=Styled(style,"",css);
        var units=new List<LabelGlyph>();
        foreach (var (run,content) in RichText(style,rich,value))
        {
            string text=content=="\u2029" ? content : content.ReplaceLineEndings("\n");
            int offset=0,cluster=0;
            foreach (var rune in text.EnumerateRunes())
            {
                if (comb>0 && units.Count==comb) break;
                if (++operations>8_000_000 || units.Count>=250_000) throw new InvalidDataException("PDF field glyph limit.");
                if (multiline && rune.Value is '\n' or '\u2029')
                    units.Add(new(run,default,Break:true,Paragraph:rune.Value=='\u2029'));
                else if (rune.Value=='\t' && rich!=null) units.Add(new(run,default,Tab:true));
                else
                {
                    var c=Rune.IsControl(rune) || rune.Value=='\u2029' ? new Rune(' ') : rune;
                    var glyph=LabelLetter(run,c);
                    if (run.PairKern && units.Count>0 && units[^1] is { Break:false,Tab:false } prev &&
                        glyph.Style.Font==prev.Style.Font)
                        units[^1]=prev with { Kern=glyph.Style.Font.PairAdjustment(prev.Letter.Id,glyph.Letter.Id) };
                    if (run.CharSpace!=0 || run.RelativeSpacing!=0)
                    {
                        if (offset>=cluster) cluster=offset+StringInfo.GetNextTextElementLength(text,offset);
                        glyph=glyph with { ClusterStart=offset+rune.Utf16SequenceLength>=cluster };
                    }
                    units.Add(glyph);
                }
                offset+=rune.Utf16SequenceLength;
            }
        }
        if (units.Count==0) { beforeCaption?.Invoke(0); return true; }
        if (!measure)
        {
            s=Clip(s,[new(Rect(x,y,w,h),s.Ctm)]);
            if (savedPart == WidgetPart.Live) ApplyLabelPaint(s,style);
        }
        var positions=new double[units.Count];
        var leaders=new string?[units.Count];
        double TabWidth(int index,double at,double auto)
        {
            var a=units[index].Style;
            var tab=a.Tabs.FirstOrDefault(t=>t.At>at+1e-6);
            leaders[index]=tab.Leader;
            if (tab.At<=at+1e-6) return a.TabInterval-at%a.TabInterval;
            double width=0;
            if (tab.Alignment!="left")
            {
                for (int i=index+1;i<units.Count;i++)
                {
                    if (units[i].Break || units[i].Tab || tab.Alignment is "decimal" or "radix" &&
                        units[i].Letter.Text is "." or ",") break;
                    width+=units[i].Horizontal(auto);
                }
                if (tab.Alignment=="center") width*=.5;
            }
            return Math.Max(0,tab.At-at-width);
        }
        void Leader(LabelStyle a,string pattern,double left,double width,double baseline,double size)
        {
            if (pattern.Length==0 || width<=0) return;
            double step=Math.Max(1,size*.32),thickness=size*.06;
            if (pattern[0] is '-' or '_')
                Emit(s,new VectorPath(new(Rect(left,baseline+(pattern[0]=='-' ? .24 : 0)*size,width,thickness),s.Ctm),a.Color));
            else
                for (double i=step*.5;i<width && i<step*4096;i+=step)
                {
                    if (++operations>8_000_000) throw new InvalidDataException("PDF tab leader limit.");
                    Emit(s,new VectorPath(new(Oval(left+i,baseline,thickness*2,thickness*2),s.Ctm),a.Color));
                }
        }
        bool Layout(double auto,bool draw)
        {
            int start=0;
            double top=y+h;
            bool paragraph=true;
            while (start<units.Count)
            {
                var lineStyle=units[start].Style;
                double indent=paragraph?lineStyle.Indent:0;
                double width=Math.Max(.01,w-lineStyle.Left-lineStyle.Right-indent);
                if (paragraph) top-=lineStyle.Before;
                int stop=start,wrap=-1;
                double length=0;
                for (;stop<units.Count && !units[stop].Break;stop++)
                {
                    var unit=units[stop];
                    double advance=comb>0 ? width/comb : unit.Tab ? TabWidth(stop,length+indent,auto) : unit.Horizontal(auto);
                    positions[stop]=advance;
                    if (multiline && stop>start && length+advance>width+1e-6)
                    {
                        if (wrap>=start) stop=wrap+1;
                        break;
                    }
                    length+=advance;
                    if (unit.Letter.Space) wrap=stop;
                }
                bool hard=stop<units.Count && units[stop].Break;
                length=0;
                int spaces=0;
                double size=units[start].Size(auto);
                for (int i=start;i<stop;i++)
                {
                    size=Math.Max(size,units[i].Size(auto));
                    if (!draw && comb>0 && units[i].Horizontal(auto)>width/comb) return false;
                    length+=positions[i];
                    if (units[i].Letter.Space && i+1<stop) spaces++;
                }
                double baseline=multiline ? top-size*.9 : y+h*.5-size*.35;
                if (!draw && (length>width+1e-6 || baseline-size*.2<y)) return false;
                if (draw && top<=y) break;
                if (draw) beforeCaption?.Invoke(length);
                double left=x+lineStyle.Left+indent+(lineStyle.Align switch
                    { 1=>(width-length)/2, 2=>width-length, _=>0 });
                double extra=lineStyle.Align==3 && !hard && stop<units.Count && spaces>0
                    ? Math.Max(0,width-length)/spaces : 0;
                if (draw)
                {
                    bool lineStart=true;
                    for (int i=start;i<stop;i++)
                    {
                        if (glyphs.Count>=1_000_000) throw new InvalidDataException("PDF glyph limit.");
                        var unit=units[i];
                        var a=unit.Style;
                        double advance=positions[i]+(unit.Letter.Space?extra:0);
                        if (unit.Tab)
                        {
                            if (leaders[i] is { Length:>0 } pattern) Leader(a,pattern,left,advance,baseline,unit.Size(auto));
                            left+=advance;
                            continue;
                        }
                        double origin=left+(comb>0?(width/comb-unit.Horizontal(auto))*.5:0);
                        s.Font=a.Font;
                        s.Size=unit.Size(auto)*a.Vertical;
                        s.Scale=a.XScale/a.Vertical;
                        s.Rise=a.BaselineShift(auto);
                        s.Fill=a.Color; s.Stroke=a.Stroke; s.Mode=a.Mode; s.Width=a.Width;
                        s.Text=Matrix.Translate(origin,baseline).Then(a.Transform);
                        if (savedPart == WidgetPart.Live) DrawLetter(s,unit.Letter,a.Resources,null,lineStart:lineStart);
                        else
                        {
                            var matrix = s.Ctm.Then(s.Text).Then(Matrix.Translate(0,s.Rise)).Then(Matrix.Scale(s.Scale,1));
                            s.Output.Add(new SavedLetter(matrix,a.Font,unit.Letter,s.Size,s.Mode,s.Fill,s.Stroke,s.Width,a.Paint));
                        }
                        lineStart=false;
                        void Rule(double amount)
                        {
                            var matrix=s.Ctm.Then(s.Text);
                            Emit(s,new VectorPath(new(Rect(0,s.Rise+amount*s.Size,advance,s.Size/16),matrix),a.Color));
                        }
                        if (a.Underline && (!a.WordLine || !unit.Letter.Space))
                        {
                            Rule(-.1);
                            if (a.DoubleLine) Rule(-.2);
                        }
                        if (a.Strike) Rule(.3);
                        if (a.Href!=null && advance>0)
                            Emit(s,new VectorLink(new(Rect(origin,baseline+s.Rise-s.Size*.2,advance,s.Size),s.Ctm),a.Href));
                        left+=advance;
                        if (comb==0) baseline+=unit.Advance(auto)*a.Transform.B;
                    }
                }
                paragraph=hard && units[stop].Paragraph;
                start=hard?stop+1:stop;
                top-=lineStyle.Leading>0 ? lineStyle.Leading : size*(lineStyle.RelativeLeading>0 ? lineStyle.RelativeLeading : 1.2);
                if (paragraph) top-=lineStyle.After;
            }
            // A final line separator places the insertion point on a new line.
            return !measure || !units[^1].Break || top - units[^1].Size(auto)*1.1 >= y - 1e-6;
        }
        double auto=Math.Min(12,h);
        if (units.Any(u=>u.Style.Size==0))
        {
            double lo=0,hi=multiline?auto:h*.9;
            for (int i=0;i<13;i++)
            {
                double mid=(lo+hi)/2;
                if (Layout(mid,false)) lo=mid;
                else hi=mid;
            }
            auto=Math.Max(.1,lo);
        }
        return Layout(auto,!measure);
    }
}
