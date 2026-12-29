using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using FreeSlate;

// Comments as a request describes them, and as a document has them.
internal static class CommentCheck
{
    // Everything is optional: what is not given stays as it is. Places are [x,y], boxes [left,top,width,height] and
    // areas the corners of a quadrilateral, eight numbers in the order of PdfQuad, or a box.
    internal sealed record Note(string? Kind = null,string? Text = null,string? Author = null,string? Subject = null,string? Color = null,double? Opacity = null,
        bool? Printed = null,bool? Hidden = null,bool? Locked = null,double[][]? Areas = null,double[]? Area = null,double[]? Place = null,double[][]? Points = null,
        double[][][]? Strokes = null,double? Width = null,string? Fill = null,double[]? Dashes = null,double? Cloud = null,PdfLineEnding? Start = null,
        PdfLineEnding? End = null,bool? Caption = null,string? Icon = null,bool? Open = null,string? Label = null,string? Picture = null,bool? Paragraph = null,
        string? Overlay = null,bool? Repeat = null,string? FileName = null,string? Data = null,string? MediaType = null,PdfTextFormat? Format = null)
    {
        static PdfPoint At(double[] p) => new(p[0],p[1]);
        static PdfViewBox Box(double[] b) => new(b[0],b[1],b[2],b[3]);
        internal static PdfQuad Quad(double[] q) => q.Length == 4 ? PdfQuad.Of(Box(q)) : new(new(q[0],q[1]),new(q[2],q[3]),new(q[4],q[5]),new(q[6],q[7]));
        // "none" takes a color away.
        internal static uint? Rgb(string? text,uint? before) => text == null ? before : text == "none" ? null : uint.Parse(text,NumberStyles.HexNumber,CultureInfo.InvariantCulture);
        PdfPoint[] Line => Points!.Select(At).ToArray();
        PdfViewBox Somewhere => Area is { } a ? Box(a) : new(20,20,100,50);
        PdfPoint Pinned => Place is { } p ? At(p) : new(20,20);

        internal PdfComment New() => On(Kind switch
        {
            "Highlight" or "Underline" or "StrikeOut" or "Squiggly" => new PdfTextMark(Enum.Parse<PdfTextMarkKind>(Kind),Areas?.Select(Quad).ToArray() ?? []),
            "Note" => new PdfNote(Pinned), "TextBox" => new PdfTextBox(Somewhere), "Ink" => new PdfInk([]), "Line" => new PdfLine(Line[0],Line[1]),
            "Rectangle" or "Ellipse" => new PdfShape(Enum.Parse<PdfShapeKind>(Kind),Somewhere), "Polygon" => new PdfPolygon(Line),
            "PolyLine" => new PdfPolygon(Line,false), "Stamp" => new PdfStamp(Somewhere), "Caret" => new PdfCaret(Somewhere),
            "Redaction" => new PdfRedactionMark(Areas?.Select(Quad).ToArray() ?? []), "File" => new PdfFileComment(Pinned,FileName ?? "file.txt"),
            _ => throw new InvalidDataException("Unknown kind of a comment.")
        });

        internal PdfComment On(PdfComment c)
        {
            c = c with
            {
                Text = Text ?? c.Text, Author = Author ?? c.Author, Subject = Subject ?? c.Subject, Color = Rgb(Color,c.Color), Opacity = Opacity ?? c.Opacity,
                Printed = Printed ?? c.Printed, Hidden = Hidden ?? c.Hidden, Locked = Locked ?? c.Locked
            };
            return c switch
            {
                PdfTextMark m => m with { Areas = Areas?.Select(Quad).ToArray() ?? m.Areas, Kind = Kind != null ? Enum.Parse<PdfTextMarkKind>(Kind) : m.Kind },
                PdfNote n => n with { Place = Place != null ? Pinned : n.Place, Icon = Icon ?? n.Icon, Open = Open ?? n.Open },
                PdfTextBox b => b with
                {
                    Area = Area != null ? Somewhere : b.Area, Format = Format ?? b.Format, Fill = Rgb(Fill,b.Fill), Width = Width ?? b.Width,
                    Callout = Points != null ? Line : b.Callout, Ending = Start ?? b.Ending
                },
                PdfInk i => i with { Strokes = Strokes?.Select(s => s.Select(At).ToArray()).ToArray() ?? i.Strokes, Width = Width ?? i.Width },
                PdfLine l => l with
                {
                    From = Points != null ? Line[0] : l.From, To = Points != null ? Line[1] : l.To, Width = Width ?? l.Width, Start = Start ?? l.Start,
                    End = End ?? l.End, Fill = Rgb(Fill,l.Fill), Dashes = Dashes ?? l.Dashes, Caption = Caption ?? l.Caption
                },
                PdfShape s => s with { Kind = Kind != null ? Enum.Parse<PdfShapeKind>(Kind) : s.Kind, Area = Area != null ? Somewhere : s.Area, Width = Width ?? s.Width, Fill = Rgb(Fill,s.Fill), Dashes = Dashes ?? s.Dashes, Cloud = Cloud ?? s.Cloud },
                PdfPolygon p => p with
                {
                    Points = Points != null ? Line : p.Points, Width = Width ?? p.Width, Fill = Rgb(Fill,p.Fill), Dashes = Dashes ?? p.Dashes, Cloud = Cloud ?? p.Cloud,
                    Start = Start ?? p.Start, End = End ?? p.End
                },
                PdfStamp s => s with { Area = Area != null ? Somewhere : s.Area, Label = Label ?? s.Label, Picture = Picture != null ? File.ReadAllBytes(Picture) : null },
                PdfCaret s => s with { Area = Area != null ? Somewhere : s.Area, Paragraph = Paragraph ?? s.Paragraph },
                PdfRedactionMark m => m with
                {
                    Areas = Areas?.Select(Quad).ToArray() ?? m.Areas, Fill = Rgb(Fill,m.Fill), Overlay = Overlay ?? m.Overlay, Repeat = Repeat ?? m.Repeat, Format = Format ?? m.Format
                },
                PdfFileComment f => f with
                {
                    Place = Place != null ? Pinned : f.Place, FileName = FileName ?? f.FileName, Data = Data != null ? Convert.FromHexString(Data) : null,
                    MediaType = MediaType ?? f.MediaType, Icon = Icon ?? f.Icon
                },
                PdfOtherComment o => o with { Area = Area != null ? Somewhere : o.Area },
                _ => c
            };
        }
    }

    static readonly JsonSerializerOptions Json = new() { Converters = { new JsonStringEnumConverter() } };

    // All comments of a document, one list for each page.
    internal static int List(PdfDocument pdf)
    {
        using (pdf)
            Console.WriteLine(JsonSerializer.Serialize(Enumerable.Range(1,pdf.PageCount).Select(n => pdf.Comments(n).Select(c =>
            {
                var item = JsonSerializer.SerializeToNode(c,c.GetType(),Json)!.AsObject();
                item["Is"] = c.GetType().Name;
                return item;
            }))));
        return 0;
    }

    // One step of a session that has to do with comments. False for others.
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        PdfComment Chosen()
        {
            var all = session.Document.Comments(step.At);
            return step.Index < 0 ? all[^-step.Index] : all.First(c => c.Index == step.Index);
        }
        void Counted(int count)
        {
            if (step.Most != 0 && count != step.Most) throw new InvalidDataException($"Expected {step.Most} places and not {count}.");
        }
        // One of the patterns that come along, or an own one.
        static Regex Pattern(string text) => typeof(PdfTextPatterns).GetProperty(text)?.GetValue(null) as Regex ?? new(text);
        switch (step.Do)
        {
            case "author": session.Author = step.Text!; break;
            case "comment":
                var added = session.AddComments(step.At,(step.Several ?? [step.Comment!]).Select(n => n.New()).ToArray());
                // What is returned is what is read.
                var known = session.Document.Comments(step.At);
                foreach (var one in added)
                    if (JsonSerializer.Serialize(one,one.GetType()) != JsonSerializer.Serialize(known.First(c => c.Name == one.Name),one.GetType()))
                        throw new InvalidDataException("Expected the comment as it was stored.");
                break;
            case "change":
                var wanted = step.Comment!.On(Chosen());
                var changed = session.ChangeComment(wanted);
                if (changed.Index != wanted.Index || changed.Text != wanted.Text) throw new InvalidDataException("Expected the comment as it was changed.");
                break;
            case "shift": session.MoveComment(Chosen(),step.Area![0],step.Area[1]); break;
            case "uncomment":
                var there = session.Document.Comments(step.At);
                session.DeleteComments(there.Where((c,i) => step.Indices == null || step.Indices.Contains(c.Index) || step.Indices.Contains(i-there.Count)).ToArray());
                break;
            case "reply": session.ReplyTo(Chosen(),step.Text!); break;
            case "state": session.SetCommentState(Chosen(),Enum.Parse<PdfCommentState>(step.Text!)); break;
            case "check": session.CheckComment(Chosen(),step.By != 0); break;
            case "mark":
                if (step.Last > 0) session.MarkText(step.At,new PdfTextRange(step.First,step.Last),step.Comment?.New());
                else if (step.Name != null) Counted(session.MarkText(Pattern(step.Name),step.Comment?.New(),step.Pages).Count);
                else session.MarkText(step.Text!,step.Comment?.New(),step.By != 0,step.Pages);
                break;
            case "apply": Counted(session.ApplyRedactions(step.Pages ?? [])); break;
            case "redact":
                var look = (PdfRedactionMark?)step.Comment?.New();
                if (step.Text != null) Counted(session.RedactText(step.Text,look,step.By != 0,step.Pages));
                else if (step.Name != null) Counted(session.RedactText(Pattern(step.Name),look,step.Pages));
                else session.Redact(step.At,step.Several?.Select(n => (PdfRedactionMark)n.New()).ToArray() ?? [look!]);
                break;
            case "suggest": session.SuggestText(step.At,new(step.First,step.Last),step.Text!); break;
            default: return false;
        }
        return true;
    }
}
