using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session for what stands on pages in addition to their content: watermarks, backgrounds, headers, footers
// and numbers. They are artifacts, nobody has them read aloud, and by that they are found again.
public sealed partial class PdfDocument
{
    sealed class ElementStep
    {
        /// <summary>What is drawn, and how it gets into a box of its size with the origin at the lower left corner.</summary>
        internal sealed record Look(Reference Form,double Width,double Height,Matrix Fit);

        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfFile.PlannedObjects objects;
        readonly Typesetter setter;
        readonly CancellationToken token;

        internal ElementStep(PdfDocument document,ObjectPlan plan,CancellationToken token)
        {
            document.RequireContentChange();
            (this.document,file,this.token) = (document,document.file,token);
            objects = new(file,plan);
            setter = document.Setter(plan);
            // 14.8.2.2.2. Older files cannot say what an artifact is.
            document.RequireVersion(objects,"1.7");
        }

        internal void Finish() => setter.Finish();

        /// <summary>Draw something on a page.</summary>
        internal void Draw(int number,bool behind,Action<PdfPage,PageOverlay,StringBuilder> draw)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = document.Page(number);
            var id = file.ReferenceTo(page.Page);
            var overlay = new PageOverlay(objects,id,page.Resources);
            var program = behind ? overlay.Under : overlay.Over;
            draw(page,overlay,program);
            if (program.Length == 0) return;
            var reader = document.Reader(page,token);
            if (behind) overlay.Below = Below(page,reader);
            overlay.Write(!behind && reader.PageProgram().Program is { } content ? reader.Isolation(content,page.Resources,token) : null);
            document.Outdated(objects,page);
        }

        // What was put behind the content before stays behind what comes now.
        int Below(PdfPage page,Interpreter reader)
        {
            var raw = page.Page.Get("Contents");
            int count = 0;
            foreach (var part in file.Resolve(raw) is object?[] several ? several : [raw])
            {
                if (file.Dictionary(part) is not { Stream:not null } stream || !Only(file.Decode(stream))) break;
                count++;
            }
            return count;

            bool Only(byte[] program)
            {
                if (program.AsSpan().TrimStart("\0\t\n\f\r "u8) is not ([] or [(byte)'q',..] or [(byte)'/',(byte)'A',..])) return false;
                var ops = reader.Operations(program,page.Resources,out bool complete,token);
                for (int i = 0; complete && i < ops.Count; i++)
                {
                    if (ops[i].Name == "q") continue;
                    if ((document.ElementKind(ops[i],page) & (PdfPageElements.Watermarks|PdfPageElements.Backgrounds)) == 0 || Closing(ops,i) is not int end) return false;
                    // One that moves what follows it belongs to that.
                    if (reader.Isolation(program[ops[i].Start..ops[end].End],page.Resources,token) != null) return false;
                    i = end;
                }
                return complete;
            }
        }

        /// <summary>14.8.2.2.2. The beginning of an artifact.</summary>
        /// <param name="bounds">What it covers, in the space of the page.</param>
        /// <param name="said">The text of a number that stands for its page.</param>
        internal string Opening(string type,string? subtype,double[] bounds,string[] edges,string? said = null)
        {
            var list = new StringBuilder("/Artifact <</Type /").Append(type);
            if (subtype != null) list.Append(" /Subtype /").Append(subtype);
            list.Append(" /BBox [").Append(PageOverlay.Numbers(bounds)).Append(']');
            if (edges.Length != 0) list.Append(" /Attached [").AppendJoin(' ',edges.Select(e => "/"+e)).Append(']');
            if (said != null) list.Append(document.Version == "2.0" ? " /ActualText " : " /Contents ").Append(ProgramEdit.Written(PdfFile.TextBytes(said)));
            return list.Append(">> BDC\n").ToString();
        }

        /// <summary>A text as a form of its own.</summary>
        internal Look Text(string text,PdfTextFormat format,bool opaque)
        {
            if (format.Size == 0) format = format with { Size = 100 };
            var layout = setter.Layout(text,format,Typesetter.Width(setter.Layout(text,format,1e6,wrap:false)),wrap:false);
            double width = Typesetter.Width(layout), height = layout.Height, free = format.Size/2;
            if (!(width > 0 && height > 0)) throw new ArgumentException("Expected a text that can be seen.");
            var program = new StringBuilder();
            var fonts = new Dict();
            setter.Show(program,layout,format,new(1,0,0,-1,0,height),font =>
            {
                string name = fonts.FirstOrDefault(f => Equals(f.Value,font)).Key ?? "F"+(fonts.Count+1).ToString(CultureInfo.InvariantCulture);
                fonts[name] = font;
                return "/"+name;
            });
            var form = new Dict
            {
                ["Type"] = "XObject",["Subtype"] = "Form",["Resources"] = new Dict { ["Font"] = fonts },
                // Some letters reach beyond their own width.
                ["BBox"] = new object?[] { Math.Round(-free,3),Math.Round(-free,3),Math.Round(width+free,3),Math.Round(height+free,3) }
            };
            if (!opaque) form["Group"] = new Dict { ["S"] = "Transparency" };
            return new(objects.Add(PageOverlay.Stream(Encoding.Latin1.GetBytes(program.ToString()),form)),width,height,Matrix.Identity);
        }

        internal Look Picture(byte[] data,int page,bool opaque)
        {
            var picture = WrittenPicture.Add(objects,data,page,opaque,token);
            return new(picture.Image,picture.Width,picture.Height,Matrix.Scale(picture.Width,picture.Height).Then(picture.Upright));
        }

        /// <summary>11.6.4.4.</summary>
        internal Reference? Opacity(double value) => value == 1 ? null : objects.Add(new Dict { ["Type"] = "ExtGState",["CA"] = value,["ca"] = value });

        /// <summary>8.11.4. A layer for what is only seen on the screen or only printed. It is in no list, nobody has to switch it.</summary>
        /// <param name="kind">Table 100. BG, FG, HF or L.</param>
        internal Reference? Layer(string name,string kind,bool screen,bool printed)
        {
            if (screen && printed) return null;
            if (!screen && !printed) throw new ArgumentException("What is neither seen on the screen nor printed is nowhere to be seen.");
            static string On(bool on) => on ? "ON" : "OFF";
            var group = objects.Add(new Dict
            {
                ["Type"] = "OCG",["Name"] = PdfFile.TextBytes(name),
                ["Usage"] = new Dict { ["PageElement"] = new Dict { ["Subtype"] = kind },["View"] = new Dict { ["ViewState"] = On(screen) },["Print"] = new Dict { ["PrintState"] = On(printed) } }
            });
            var properties = objects.Own(file.ReferenceTo(file.Catalog),"OCProperties",create:true)!.Value;
            Append(properties,"OCGs",group);
            var config = objects.Own(properties,"D",create:true)!.Value;
            // The events decide where it is seen. The layer itself is on, some programs never print one that is off.
            if (objects.Name(objects.Dictionary(config)!.Get("BaseState")) is "OFF" or "Unchanged") Append(config,"ON",group);
            foreach (string usage in new[] { "View","Print" })
                Append(config,"AS",new Dict { ["Event"] = usage,["Category"] = new object?[] { usage },["OCGs"] = new object?[] { group } });
            return group;

            void Append(Reference owner,string key,object item) => objects.Set(owner,key,objects.Array(objects.Dictionary(owner)!.Get(key)).Append(item).ToArray());
        }

        /// <summary>The operators that draw a look at its place on the page.</summary>
        internal static void Show(PageOverlay overlay,StringBuilder program,Look look,Matrix place,Reference? opacity)
        {
            program.Append("q\n");
            if (opacity is { } state) program.Append(overlay.Use("ExtGState",state,"GS")).Append(" gs\n");
            program.Append(PageOverlay.Numbers(place.Then(look.Fit))).Append(" cm\n").Append(overlay.Use("XObject",look.Form,"Fm")).Append(" Do\nQ\n");
        }

        internal static void Layered(PageOverlay overlay,StringBuilder program,Reference? layer,Action draw)
        {
            if (layer is { } group) program.Append("/OC ").Append(overlay.Use("Properties",group,"OC")).Append(" BDC\n");
            draw();
            if (layer != null) program.Append("EMC\n");
        }

        /// <summary>From the box of an element, with its origin at the lower left corner, to the page as it is displayed.</summary>
        /// <param name="scale">How much of the page it takes, or null for its own size.</param>
        internal static Matrix Placed(PdfPage page,double width,double height,double? scale,double angle,PdfPagePlace place,double right,double down)
        {
            double turn = angle*Math.PI/180, cos = Math.Cos(turn), sin = Math.Sin(turn);
            double w = width*Math.Abs(cos)+height*Math.Abs(sin), h = width*Math.Abs(sin)+height*Math.Abs(cos);
            double size = scale is double share ? share*Math.Min(page.Width/w,page.Height/h) : 1;
            double x = Middle((int)place%3,page.Width,w*size)+right, y = Middle((int)place/3,page.Height,h*size)+down;
            // On the page as it is displayed y points down.
            return new(size*cos,-size*sin,-size*sin,-size*cos,x-size*(cos*width/2-sin*height/2),y+size*(sin*width/2+cos*height/2));

            static double Middle(int side,double space,double length) => side switch { 0 => length/2, 1 => space/2, _ => space-length/2 };
        }

        /// <summary>The upright box around something, by its corners.</summary>
        internal static double[] Around(Matrix place,double width,double height)
        {
            (double X,double Y)[] corners = [place.Map((0,0)),place.Map((width,0)),place.Map((0,height)),place.Map((width,height))];
            return [corners.Min(c => c.X),corners.Min(c => c.Y),corners.Max(c => c.X),corners.Max(c => c.Y)];
        }

        /// <summary>Write up to three texts at the upper or at the lower edge of a page: at the left, in the middle and at the right.</summary>
        internal void Edge(PdfPage page,PageOverlay overlay,StringBuilder program,bool top,string[] texts,PdfTextFormat format,PdfMargins margins,string subtype,string? said)
        {
            var back = page.Transform.Invert();
            var shown = new StringBuilder();
            double[]? bounds = null;
            for (int side = 0; side < 3; side++)
            {
                if (string.IsNullOrWhiteSpace(texts[side])) continue;
                var own = format with { Alignment = side switch { 0 => PdfTextAlignment.Left, 1 => PdfTextAlignment.Center, _ => PdfTextAlignment.Right } };
                double width = Typesetter.Width(setter.Layout(texts[side],own,1e6,wrap:false));
                var layout = setter.Layout(texts[side],own,width,wrap:false);
                double x = side switch { 0 => margins.Left, 1 => (margins.Left+page.Width-margins.Right-width)/2, _ => page.Width-margins.Right-width };
                var place = back.Then(Matrix.Translate(x,top ? margins.Top : page.Height-margins.Bottom-layout.Height));
                setter.Show(shown,layout,own,place,font => overlay.Use("Font",font,"F"));
                var area = Around(place,width,layout.Height);
                bounds = bounds == null ? area : [Math.Min(bounds[0],area[0]),Math.Min(bounds[1],area[1]),Math.Max(bounds[2],area[2]),Math.Max(bounds[3],area[3])];
            }
            if (bounds != null) program.Append(Opening("Pagination",subtype,bounds,[top ? "Top" : "Bottom"],said)).Append(shown).Append("EMC\n");
        }
    }

    // 12.3.4 and 14.5. A page that looks different has no small picture any more, and says when it was changed.
    void Outdated(PdfFile.PlannedObjects objects,PdfPage page)
    {
        var id = file.ReferenceTo(page.Page);
        if (page.Page.ContainsKey("Thumb")) objects.Set(id,"Thumb",null);
        if (page.Page.ContainsKey("LastModified")) objects.Set(id,"LastModified",InfoStamp(DateTime.UtcNow));
    }

    static void CheckLook(byte[]? picture,int page,double opacity,double? scale,PdfPagePlace place,string argument)
    {
        if (!(opacity is >= 0 and <= 1)) throw new ArgumentException("Expected an opacity from 0 to 1.",argument);
        if (scale is double size && !(size is > 0 and <= 100)) throw new ArgumentException("Expected a positive scale.",argument);
        if (picture != null && page < 1) throw new ArgumentException("The pages of a picture are counted from 1.",argument);
        if (!Enum.IsDefined(place)) throw new ArgumentException("Unknown place on a page.",argument);
    }

    internal void BuildWatermark(ObjectPlan plan,PdfWatermark mark,IReadOnlyList<int> numbers,CancellationToken token)
    {
        const string argument = "watermark";
        CheckLook(mark.Picture,mark.PicturePage,mark.Opacity,mark.Scale,mark.Place,argument);
        mark.Format.Check(argument);
        if (!double.IsFinite(mark.Angle) || !(Math.Abs(mark.OffsetX) <= 1e6 && Math.Abs(mark.OffsetY) <= 1e6)) throw new ArgumentException("Expected an angle and an offset within a page.",argument);
        if (mark.Picture == null == string.IsNullOrWhiteSpace(mark.Text)) throw new ArgumentException("Expected a text or a picture for a watermark.",argument);
        var step = new ElementStep(this,plan,token);
        var look = mark.Picture is { } data ? step.Picture(data,mark.PicturePage,mark.Opacity == 1) : step.Text(mark.Text,mark.Format,mark.Opacity == 1);
        var layer = step.Layer("Watermark",mark.Behind ? "BG" : "FG",mark.OnScreen,mark.Printed);
        var opacity = step.Opacity(mark.Opacity);
        double? scale = mark.Scale ?? (mark.Picture == null && mark.Format.Size == 0 ? .8 : null);
        foreach (int number in numbers)
            step.Draw(number,mark.Behind,(page,overlay,program) =>
            {
                var place = page.Transform.Invert().Then(ElementStep.Placed(page,look.Width,look.Height,scale,mark.Angle,mark.Place,mark.OffsetX,mark.OffsetY));
                program.Append(step.Opening("Pagination","Watermark",ElementStep.Around(place,look.Width,look.Height),[]));
                ElementStep.Layered(overlay,program,layer,() => ElementStep.Show(overlay,program,look,place,opacity));
                program.Append("EMC\n");
            });
        step.Finish();
    }

    internal void BuildBackground(ObjectPlan plan,PdfPageBackground ground,IReadOnlyList<int> numbers,CancellationToken token)
    {
        const string argument = "background";
        CheckLook(ground.Picture,ground.PicturePage,ground.Opacity,ground.Scale,ground.Place,argument);
        if (ground.Color > 0xffffff) throw new ArgumentException("Expected a color as 0xRRGGBB.",argument);
        if (ground.Picture == null && ground.Color == null) throw new ArgumentException("Expected a color or a picture for a background.",argument);
        var step = new ElementStep(this,plan,token);
        var look = ground.Picture is { } data ? step.Picture(data,ground.PicturePage,ground.Opacity == 1) : null;
        var layer = step.Layer("Background","BG",ground.OnScreen,ground.Printed);
        var opacity = step.Opacity(ground.Opacity);
        foreach (int number in numbers)
            step.Draw(number,true,(page,overlay,program) =>
            {
                // Also where the page is cut off now.
                double[] box = [Math.Floor(1000*Math.Min(page.MediaBox[0],page.CropBox[0]))/1000,Math.Floor(1000*Math.Min(page.MediaBox[1],page.CropBox[1]))/1000,
                    Math.Ceiling(1000*Math.Max(page.MediaBox[2],page.CropBox[2]))/1000,Math.Ceiling(1000*Math.Max(page.MediaBox[3],page.CropBox[3]))/1000];
                program.Append(step.Opening("Background",null,box,["Top","Bottom","Left","Right"]));
                ElementStep.Layered(overlay,program,layer,() =>
                {
                    if (ground.Color is uint color)
                    {
                        program.Append("q\n");
                        if (opacity is { } state) program.Append(overlay.Use("ExtGState",state,"GS")).Append(" gs\n");
                        program.Append(PageOverlay.Numbers((color >> 16 & 255)/255d,(color >> 8 & 255)/255d,(color & 255)/255d)).Append(" rg\n")
                            .Append(PageOverlay.Numbers(box[0],box[1],box[2]-box[0],box[3]-box[1])).Append(" re f\nQ\n");
                    }
                    if (look != null)
                        ElementStep.Show(overlay,program,look,page.Transform.Invert().Then(ElementStep.Placed(page,look.Width,look.Height,ground.Scale,0,ground.Place,0,0)),opacity);
                });
                program.Append("EMC\n");
            });
        step.Finish();
    }

    static void CheckEdges(PdfTextFormat format,PdfMargins margins,string argument)
    {
        format.Check(argument);
        if (format.Size == 0) throw new ArgumentException("Expected a size for the letters.",argument);
        foreach (double margin in new[] { margins.Left,margins.Top,margins.Right,margins.Bottom })
            if (!(Math.Abs(margin) <= 14400)) throw new ArgumentException("Expected margins within a page.",argument);
    }

    internal void BuildHeaderFooter(ObjectPlan plan,PdfHeaderFooter texts,IReadOnlyList<int> numbers,CancellationToken token)
    {
        const string argument = "texts";
        CheckEdges(texts.Format,texts.Margins,argument);
        string[] all = [texts.HeaderLeft,texts.HeaderCenter,texts.HeaderRight,texts.FooterLeft,texts.FooterCenter,texts.FooterRight];
        if (all.All(string.IsNullOrWhiteSpace)) throw new ArgumentException("Expected a text for a header or a footer.",argument);
        int first = numbers.Count == 0 ? 1 : numbers.Min();
        long shift = (texts.FirstNumber ?? first)-(long)first;
        var culture = texts.Culture ?? CultureInfo.CurrentCulture;
        var date = texts.Date ?? DateTime.Now;
        string? title = null;
        string Filled(string text,int number) => Fill(text,(name,format) => name switch
        {
            "page" => (number+shift).ToString(format,culture), "pages" => (PageCount+shift).ToString(format,culture), "label" => PageLabel(number),
            "date" => date.ToString(format ?? "d",culture), "title" => title ??= Title, _ => null
        });
        // Also where there is no page to write it on.
        foreach (string text in all) Filled(text,first);
        var step = new ElementStep(this,plan,token);
        foreach (int number in numbers)
            step.Draw(number,false,(page,overlay,program) =>
            {
                var filled = Array.ConvertAll(all,t => Filled(t,number));
                step.Edge(page,overlay,program,true,filled[..3],texts.Format,texts.Margins,"Header",null);
                step.Edge(page,overlay,program,false,filled[3..],texts.Format,texts.Margins,"Footer",null);
            });
        step.Finish();
    }

    [GeneratedRegex(@"\{\{|\}\}|\{([a-z]+)(?::([^{}]*))?\}|[{}]")]
    private static partial Regex Braces();

    // A text with the words in braces replaced.
    static string Fill(string text,Func<string,string?,string?> value) => Braces().Replace(text,m =>
    {
        if (m.Value is "{{" or "}}") return m.Value[..1];
        try
        {
            if (m.Groups[1].Success && value(m.Groups[1].Value,m.Groups[2].Success ? m.Groups[2].Value : null) is { } said) return said;
        }
        catch (FormatException ex) { throw new ArgumentException("Unknown form of a value in the text of a header or a footer: "+m.Value,ex); }
        throw new ArgumentException("Unknown word in the text of a header or a footer: "+m.Value+". Braces that are meant themselves are doubled.");
    });

    internal void BuildBatesNumbers(ObjectPlan plan,PdfBatesNumbers numbers,IReadOnlyList<int> pages,CancellationToken token)
    {
        const string argument = "numbers";
        CheckEdges(numbers.Format,numbers.Margins,argument);
        if (!Enum.IsDefined(numbers.Place) || (int)numbers.Place/3 == 1) throw new ArgumentException("A number stands at the upper or at the lower edge of its page.",argument);
        if (numbers.First < 0 || numbers.First > long.MaxValue-pages.Count) throw new ArgumentException("Expected a number that is not negative.",argument);
        if (numbers.Digits is < 1 or > 30) throw new ArgumentException("Expected 1 to 30 digits.",argument);
        var step = new ElementStep(this,plan,token);
        bool top = (int)numbers.Place < 3;
        for (int i = 0; i < pages.Count; i++)
        {
            string said = numbers.Prefix+(numbers.First+i).ToString("D"+numbers.Digits.ToString(CultureInfo.InvariantCulture),CultureInfo.InvariantCulture)+numbers.Suffix;
            string[] texts = ["","",""];
            texts[(int)numbers.Place%3] = said;
            step.Draw(pages[i],false,(page,overlay,program) =>
                step.Edge(page,overlay,program,top,texts,numbers.Format,numbers.Margins,Version == "2.0" ? "Bates" : top ? "Header" : "Footer",said));
        }
        step.Finish();
    }

    // Which of the elements an artifact is. Programs that are older than the names of the standard have their own ones.
    PdfPageElements ElementKind(ContentOperation op,PdfPage page)
    {
        if (op is not { Name:"BDC",Operands:["Artifact",var list] }) return PdfPageElements.None;
        var d = list as Dict ?? (list is string name ? file.Dictionary(file.Dictionary(page.Resources.Get("Properties"))?.Get(name)) : null);
        if (d == null) return PdfPageElements.None;
        string type = file.Name(d.Get("Type")), subtype = file.Name(d.Get("Subtype"));
        if (subtype is "Bates" or "BatesN") return PdfPageElements.BatesNumbers;
        if (subtype is "Header" or "Footer" or "PageNum") return file.Resolve(d.Get("Contents")) is byte[] ? PdfPageElements.BatesNumbers : PdfPageElements.HeadersAndFooters;
        if (subtype == "Watermark") return PdfPageElements.Watermarks;
        // The ground of a table is one of these as well.
        if (subtype == "Background" || type == "Background" && (d.Get("Attached") != null || file.Rectangle(d.Get("BBox")) is [var x,var y,var r,var t] &&
            x <= page.CropBox[0]+1 && y <= page.CropBox[1]+1 && r >= page.CropBox[2]-1 && t >= page.CropBox[3]-1)) return PdfPageElements.Backgrounds;
        return PdfPageElements.None;
    }

    // 14.6.1. Where marked content ends.
    static int? Closing(List<ContentOperation> ops,int start)
    {
        int depth = 0;
        for (int i = start; i < ops.Count; i++)
            if (ops[i].Name is "BDC" or "BMC") depth++;
            else if (ops[i].Name == "EMC" && --depth == 0) return i;
        return null;
    }

    /// <summary>Take elements away from pages, also those that other programs have put there.</summary>
    internal int BuildElementRemoval(ObjectPlan plan,PdfPageElements which,IReadOnlyList<int> numbers,CancellationToken token)
    {
        RequireContentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        AnnotationStep? step = null;
        int count = 0;
        foreach (int number in numbers)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(number);
            if ((which & PdfPageElements.Watermarks) != 0)
            {
                // 12.5.6.22. One that has its place on the paper and not on the page.
                var items = file.Array(page.Page.Get("Annots"));
                var marks = Enumerable.Range(0,items.Length).Where(i => file.Name(file.Dictionary(items[i])?.Get("Subtype")) == "Watermark").ToHashSet();
                if (marks.Count != 0)
                {
                    step ??= new(this,plan,token);
                    step.Take(number,marks);
                    count += marks.Count;
                }
            }
            var reader = Reader(page,token);
            if (reader.PageProgram().Program is not { } program || program.AsSpan().IndexOf("/Artifact"u8) < 0) continue;
            var ops = reader.Operations(program,page.Resources,out bool complete,token);
            var cuts = new List<(int From,int To,string Text)>();
            int found = 0;
            bool text = false;
            for (int i = 0; i < ops.Count; i++)
            {
                if (ops[i].Name is "BT" or "ET") text = ops[i].Name == "BT";
                if ((ElementKind(ops[i],page) & which) == 0 || Closing(ops,i) is not int end) continue;
                if (Cut(ops,i,end,text,cuts)) found++;
                for (; i < end; i++)
                    if (ops[i].Name is "BT" or "ET") text = ops[i].Name == "BT";
            }
            if (found == 0) continue;
            count += found;
            byte[] rest = ProgramEdit.Spliced(program,cuts);
            var id = file.ReferenceTo(page.Page);
            objects.Set(id,"Contents",rest.AsSpan().IndexOfAnyExcept("\0\t\n\f\r "u8) < 0 ? null : objects.Add(PageOverlay.Stream(rest)));
            Outdated(objects,page);
            if (!complete) continue;
            // What was only there for them is not kept.
            HashSet<(string,string)> before = [], after = [];
            ProgramEdit.Used(ops,before);
            ProgramEdit.Used(reader.Operations(rest,page.Resources,out _,token),after);
            if (ProgramEdit.Shares(file,page.Resources,after)) continue;
            var names = new ResourceNames(objects,page.Resources);
            foreach (var (category,name) in before.Except(after)) names.Drop(category,name);
            if (names.Changed) objects.Set(id,"Resources",names.Entries);
        }
        step?.Finish();
        return count;
    }

    // What a section paints goes. What it changes for everything behind it stays.
    /// <param name="text">Whether the section begins within a text.</param>
    static bool Cut(List<ContentOperation> ops,int from,int to,bool text,List<(int From,int To,string Text)> cuts)
    {
        int depth = 0;
        bool alone = !text, open = text, shown = false;
        for (int i = from+1; i < to; i++)
            switch (ops[i].Name)
            {
                case "q": depth++; break;
                case "Q": alone &= --depth >= 0; break;
                case "BT": open = true; break;
                case "ET": open = false; break;
                case "Tj" or "TJ" or "'" or "\"": shown |= open; alone &= open && ops[i].Name != "\"" || depth > 0; break;
                case "Td" or "Tm" or "T*": break;
                case "BDC" or "BMC" or "EMC" or "MP" or "DP" or "Do" or "sh" or "BI" or "BX" or "EX": break;
                case "m" or "l" or "c" or "v" or "y" or "h" or "re" or "f" or "F" or "f*" or "S" or "s" or "B" or "B*" or "b" or "b*" or "n": break;
                default: alone &= depth > 0; break;
            }
        if (alone && depth == 0 && !open)
        {
            cuts.Add((ops[from].Start,ops[to].End,""));
            return true;
        }
        // 9.4.4. A text that goes on where this one ends has nothing else that says where that is.
        if (shown && open)
            for (int i = to+1; i < ops.Count && ops[i].Name is not ("ET" or "Tm" or "Td" or "TD" or "T*" or "'" or "\""); i++)
                if (ops[i].Name is "Tj" or "TJ") return false;
        for (int i = from; i <= to; i++)
        {
            string? next = i == from || i == to ? "" : ops[i].Name switch
            {
                "Do" or "sh" or "BI" or "Tj" or "TJ" => "", "'" => "T*",
                "\"" when ops[i].Operands is [var word,var letter,_] => ProgramEdit.Written(word)+" Tw "+ProgramEdit.Written(letter)+" Tc T*",
                "f" or "F" or "f*" or "S" or "s" or "B" or "B*" or "b" or "b*" => "n", _ => null
            };
            if (next != null) cuts.Add((ops[i].Start,ops[i].End,next));
        }
        return true;
    }
}
