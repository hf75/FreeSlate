using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>The comments of a page, the topmost one last. Replies are among them. What somebody has decided about
        /// a comment is not a comment of its own: <see cref="CommentThreads"/> says it.</summary>
        public IReadOnlyList<PdfComment> Comments(int page)
        {
            CheckExtraction();
            return ReadComments(page);
        }

        internal IReadOnlyList<PdfComment> ReadComments(int number)
        {
            var page = Page(number);
            return page.Xfa != null || page.Page.Get("Annots") == null ? [] :
                new Interpreter(file,fonts,hidden,page,_ => null).ReadComments(number);
        }
    }
}

namespace FreeSlate.Pdf
{
    // 12.5.6. What annotations say, in the terms of the page as it is shown.
    sealed partial class Interpreter
    {
        static double Tidy(double value) => Math.Round(value,5) is var n && n == 0 ? 0 : n;

        static PdfPoint Place(Matrix map,double x,double y)
        {
            var (a,b) = map.Map((x,y));
            return new(Tidy(a),Tidy(b));
        }

        static PdfViewBox Box(Matrix map,double x,double y,double r,double t)
        {
            var (a,b) = map.Map((x,y));
            var (c,d) = map.Map((r,t));
            return new(Tidy(Math.Min(a,c)),Tidy(Math.Min(b,d)),Tidy(Math.Abs(c-a)),Tidy(Math.Abs(d-b)));
        }

        /// <summary>How long a length of one is that is given in the units of the page.</summary>
        internal static double UnitOf(Matrix map) => Math.Sqrt(Math.Abs(map.A*map.D-map.B*map.C));

        internal IReadOnlyList<PdfComment> ReadComments(int number)
        {
            var result = new List<PdfComment>();
            var items = file.Array(page.Page.Get("Annots"));
            var layout = file.Threads(page.Page);
            int text = 32_000_000, points = 4_000_000;
            for (int i = 0; i < items.Length; i++)
            {
                if (layout.Item(i) is not { } own || file.Name(own.Get("Subtype")) is var type && !PdfFile.IsMarkup(type) ||
                    type == "Text" && (own.Get("State") != null || own.Get("StateModel") != null)) continue;
                var shared = layout.GroupAttributes(i,own);
                int flags = (int)file.Num(own.Get("F"));
                double[] rect = file.Rectangle(own.Get("Rect")) is [var x,var y,var r,var t] && r >= x && t >= y ? [x,y,r,t] : [0,0,0,0];
                var map = AnnotationTransform(page.Transform,flags,type,rect[0],rect[3],1);
                string content = layout.Content(shared,ref text).ReplaceLineEndings("\n");
                var bounds = Box(map,rect[0],rect[1],rect[2],rect[3]);
                var kind = ReadComment(own,type,rect,map,bounds,ref points) ?? new PdfOtherComment(type,bounds);
                double opacity = Math.Clamp(file.Num(own.Get("CA"),1),0,1);
                result.Add(kind with
                {
                    Author = layout.Text(shared,"T",ref text), Text = content, Subject = layout.Text(shared,"Subj",ref text),
                    // The color of a text box is the one behind its text.
                    Color = type == "FreeText" ? kind.Color : AnnotationColor(shared.Get("C")) & 0xffffff,
                    Opacity = Math.Round(opacity,4), Printed = (flags & 4) != 0, Hidden = (flags & 2) != 0, Locked = (flags & (64|128|512)) != 0,
                    Page = number, Index = i, Name = layout.Text(own,"NM",ref text), ReplyTo = layout.Reply(i) ? layout.Parent(i) : null,
                    Created = Date(shared.Get("CreationDate")), Modified = Date(shared.Get("M")), Bounds = bounds
                });
            }
            return result.AsReadOnly();
        }

        DateTimeOffset? Date(object? raw)
        {
            if (file.Resolve(raw) is not byte[] { Length:<=128 } bytes || PdfMetadataDate.Parse(file.Text(bytes),pdfOnly:true) is not { UtcTicks:{ } ticks } date ||
                ticks < TimeSpan.TicksPerDay || ticks > DateTime.MaxValue.Ticks-TimeSpan.TicksPerDay) return null;
            return new DateTimeOffset(ticks,TimeSpan.Zero).ToOffset(TimeSpan.FromMinutes(Math.Clamp(date.EffectiveOffsetMinutes ?? 0,-840,840)));
        }

        PdfComment? ReadComment(Dict d,string type,double[] rect,Matrix map,PdfViewBox bounds,ref int budget)
        {
            double unit = UnitOf(map);
            uint? Rgb(string key) => AnnotationColor(d.Get(key)) & 0xffffff;
            int left = budget;
            double[] Values(object? raw)
            {
                var values = file.Numbers(raw);
                if ((left -= values.Length) < 0) throw new InvalidDataException("PDF comment geometry limit.");
                return values;
            }
            PdfPoint[] Points(double[] values) => Enumerable.Range(0,values.Length/2).Select(i => Place(map,values[2*i],values[2*i+1])).ToArray();
            PdfPoint[] Path()
            {
                // Correction #444. Of a curve only the end is a point of the line.
                var segments = file.Array(d.Get("Path")).Select(Values).Where(v => v.Length is 2 or 6).ToArray();
                return segments.Select(v => Place(map,v[^2],v[^1])).ToArray();
            }
            PdfQuad[] Areas()
            {
                var values = Values(d.Get("QuadPoints"));
                if (values.Length < 8) return [PdfQuad.Of(bounds)];
                return Quads(values).Select(q => new PdfQuad(Place(map,q.TopLeft.X,q.TopLeft.Y),Place(map,q.TopRight.X,q.TopRight.Y),
                    Place(map,q.Left.X,q.Left.Y),Place(map,q.Right.X,q.Right.Y))).ToArray();
            }
            PdfViewBox Inner() => file.Numbers(d.Get("RD")) is [>= 0 and var l,>= 0 and var t,>= 0 and var r,>= 0 and var b] &&
                l+r < rect[2]-rect[0] && t+b < rect[3]-rect[1] ? Box(map,rect[0]+l,rect[1]+b,rect[2]-r,rect[3]-t) : bounds;
            var pen = Border(d,0xff000000);
            double width = Tidy((pen?.Width ?? 0)*unit);
            var dashes = pen is { Dash:{ Length:>0 } dash } ? dash.Select(n => Tidy(n*unit)).ToArray() : null;
            double cloud = file.Dictionary(d.Get("BE")) is { } effect && file.Name(effect.Get("S")) == "C" ? Math.Clamp(file.Num(effect.Get("I")),0,2) : 0;
            var ends = file.Array(d.Get("LE")).Select(e => Ending(file.Name(e))).ToArray();
            PdfLineEnding End(int i) => i < ends.Length ? ends[i] : PdfLineEnding.None;

            PdfComment? comment = type switch
            {
                "Highlight" => new PdfTextMark(PdfTextMarkKind.Highlight,Areas()),
                "Underline" => new PdfTextMark(PdfTextMarkKind.Underline,Areas()),
                "StrikeOut" => new PdfTextMark(PdfTextMarkKind.StrikeOut,Areas()),
                "Squiggly" => new PdfTextMark(PdfTextMarkKind.Squiggly,Areas()),
                "Text" => new PdfNote(Place(map,rect[0],rect[3])) { Icon = AnnotationWriter.TextOf(file.Name(d.Get("Name"),"Note")),Open = file.Resolve(d.Get("Open")) is true },
                "FreeText" => TextBox(),
                "Ink" => new PdfInk(file.Array(d.Get("InkList")).Select(s => (IReadOnlyList<PdfPoint>)Points(Values(s))).Where(s => s.Count != 0).ToArray() is { Length:>0 } strokes
                    ? strokes : [Path()]) { Width = width },
                "Line" when Values(d.Get("L")) is { Length:4 } line => new PdfLine(Place(map,line[0],line[1]),Place(map,line[2],line[3]))
                    { Width = width,Dashes = dashes,Fill = Rgb("IC"),Start = End(0),End = End(1),Caption = file.Resolve(d.Get("Cap")) is true },
                "Square" or "Circle" => new PdfShape(type == "Circle" ? PdfShapeKind.Ellipse : PdfShapeKind.Rectangle,Inner())
                    { Width = width,Dashes = dashes,Fill = Rgb("IC"),Cloud = cloud },
                "Polygon" or "PolyLine" => new PdfPolygon(Points(Values(d.Get("Vertices"))) is { Length:>1 } corners ? corners : Path(),type == "Polygon")
                    { Width = width,Dashes = dashes,Fill = Rgb("IC"),Cloud = cloud,Start = End(0),End = End(1) },
                "Stamp" => new PdfStamp(bounds) { Label = AnnotationWriter.TextOf(file.Name(d.Get("Name"))) },
                "Caret" => new PdfCaret(Inner()) { Paragraph = file.Name(d.Get("Sy")) == "P" },
                "Redact" => new PdfRedactionMark(Areas()) { Fill = Rgb("IC"),Overlay = file.Text(d.Get("OverlayText")).ReplaceLineEndings("\n"),
                    Repeat = file.Resolve(d.Get("Repeat")) is true,Format = TextFormat(d,unit) },
                "FileAttachment" => FileComment(),
                _ => null
            };
            budget = left;
            return comment;

            PdfTextBox TextBox()
            {
                var style = AppearanceStyle(d,null);
                bool pointed = file.Name(d.Get("IT")) == "FreeTextCallout" && Values(d.Get("CL")) is { Length:4 or 6 };
                return new(Inner())
                {
                    Format = TextFormat(d,unit), Fill = Rgb("C"), Width = width, Color = style.Color & 0xffffff,
                    Callout = pointed ? Points(file.Numbers(d.Get("CL"))) : null, Ending = pointed ? Ending(file.Name(d.Get("LE"))) : PdfLineEnding.OpenArrow
                };
            }

            PdfFileComment FileComment()
            {
                var spec = file.Resolve(d.Get("FS"));
                var known = spec as Dict;
                var data = file.Dictionary(known?.Get("EF")) is { } embedded ? file.Dictionary(embedded.Get("UF") ?? embedded.Get("F")) : null;
                return new(Place(map,rect[0],rect[3]),file.Text(known == null ? spec : known.Get("UF") ?? known.Get("F")))
                {
                    Icon = AnnotationWriter.TextOf(file.Name(d.Get("Name"),"PushPin")), MediaType = file.Name(data?.Get("Subtype"),"application/octet-stream")
                };
            }
        }

        internal static PdfLineEnding Ending(string name) => name switch
        {
            "OpenArrow" => PdfLineEnding.OpenArrow, "ClosedArrow" => PdfLineEnding.ClosedArrow, "ROpenArrow" => PdfLineEnding.ReversedOpenArrow,
            "RClosedArrow" => PdfLineEnding.ReversedClosedArrow, "Butt" => PdfLineEnding.Butt, "Slash" => PdfLineEnding.Slash,
            "Diamond" => PdfLineEnding.Diamond, "Square" => PdfLineEnding.Square, "Circle" => PdfLineEnding.Circle, _ => PdfLineEnding.None
        };

        internal static string EndingName(PdfLineEnding ending) => ending switch
        {
            PdfLineEnding.ReversedOpenArrow => "ROpenArrow", PdfLineEnding.ReversedClosedArrow => "RClosedArrow", _ => ending.ToString()
        };

        // The format of the whole text, from the default appearance and, where it is given, the default style.
        // What parts of a rich text have in addition is not a part of it.
        internal PdfTextFormat TextFormat(Dict d,double unit,Dict? form = null)
        {
            var style = AppearanceStyle(d,form);
            string css = form == null ? file.Text(d.Get("DS")) : "";
            if (css.Length is > 0 and <= 65536) style = Styled(style,"",css);
            string family = style.Families.Length > 0 ? style.Families[0].Name : style.Font.Name;
            bool bold = style.Bold, italic = style.Italic;
            if (style.Families.Length == 0)
            {
                bold |= family.Contains("Bold",StringComparison.OrdinalIgnoreCase);
                italic |= family.Contains("Italic",StringComparison.OrdinalIgnoreCase) || family.Contains("Oblique",StringComparison.OrdinalIgnoreCase);
                family = family.Split('-',',')[0];
                // 9.9.2. A font that has been cut down has a tag before its name.
                if (family is [>= 'A' and <= 'Z',_,_,_,_,_,'+',_,..]) family = family[7..];
            }
            return new()
            {
                Font = family.Length == 0 ? "Helvetica" : family, Size = Tidy(style.FaceSize(form == null ? 12 : 0)*unit), Bold = bold, Italic = italic,
                Underline = style.Underline, StrikeOut = style.Strike, Color = style.Color & 0xffffff,
                Alignment = (PdfTextAlignment)Math.Clamp(style.Align,0,3), LineSpacing = style.RelativeLeading > 0 ? style.RelativeLeading : 1,
                LetterSpacing = Tidy(style.CharSpace*unit)
            };
        }
    }
}
