using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using FreeSlate;

static class ItemCheck
{
    static string N(double value) => value.ToString("0.#",CultureInfo.InvariantCulture);

    static FreeSlate.Pdf.PageReading Read(PdfDocument document,int page,bool tagged = true) => document.ReadLines(page,default,tagged);

    /// <summary>The steps that change what is written and drawn on a page.</summary>
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        switch (step.Do)
        {
            case "substitute":
                int count = step.Name != null ? session.ReplaceText(new Regex(step.Name),step.To!,step.Pages,step.Wrap) : session.ReplaceText(step.Text!,step.To!,step.By != 0,step.Pages,step.Wrap);
                if (step.Most >= 0 && count != step.Most) throw new InvalidDataException($"Replaced {count} texts.");
                return true;
            // Every letter is written anew, although nothing changes.
            case "echo":
                var pattern = new Regex(step.Name!);
                session.Step("Echo",(pdf,plan) => pdf.BuildTextChanges(plan,step.Pages ?? Enumerable.Range(1,pdf.PageCount),(_,reading) => reading.Paragraphs.Where(p => !p.Lines.All(l => l.Letters.All(c => c.Mark.Look?.Blank == true)))
                    .Select(p => (p,(IReadOnlyList<FreeSlate.Pdf.TextEdit>)pattern.Matches(reading.Say(p).Text).Select(m => new FreeSlate.Pdf.TextEdit(m.Index,m.Length,m.Value)).ToList())).Where(p => p.Item2.Count != 0).ToList(),step.Wrap,default));
                return true;
            case "retext": session.ReplaceText(step.At,Range(session,step),step.To!,step.Wrap); return true;
            case "format": session.FormatText(step.At,Range(session,step),step.Look!,step.Wrap); return true;
            case "say": session.ChangeText((PdfTextItem)Item(),step.To!,step.Wrap); return true;
            case "resay": session.ReplaceText((PdfTextItem)Item(),new(step.First,step.Last),step.To!,step.Wrap); return true;
            case "dress":
                if (step.Last == 0) session.FormatText((PdfTextItem)Item(),step.Look!);
                else session.FormatText((PdfTextItem)Item(),new(step.First,step.Last),step.Look!,step.Wrap);
                return true;
            case "write":
                var text = step.Area is [var x,var y] ? session.AddText(step.At,step.To!,new PdfPoint(x,y),step.Format) : session.AddText(step.At,step.To!,Quad(step.Area!),step.Format);
                Expect(text,step.From);
                return true;
            case "picture": Expect(session.AddPicture(step.At,step.Image ?? File.ReadAllBytes(step.File!),Quad(step.Area!),step.Picture),step.From); return true;
            case "exchange": session.ReplacePicture((PdfPictureItem)Item(),step.Image ?? File.ReadAllBytes(step.File!),step.By != 0,step.Picture); return true;
            case "trim": session.CropPicture((PdfPictureItem)Item(),step.Area![0],step.Area[1],step.Area[2],step.Area[3]); return true;
            case "alt": session.DescribePicture((PdfPictureItem)Item(),step.To); return true;
            case "erase": session.DeleteItems(Items()); return true;
            case "displace": session.MoveItems(step.Area![0],step.Area[1],Items()); return true;
            case "place":
                var item = Item();
                session.PlaceItem(item,step.Area != null ? Quad(step.Area) : item.Area.Turned(step.Turn).Scaled(step.Scale));
                return true;
            case "front": session.BringToFront(Items()); return true;
            case "back": session.SendToBack(Items()); return true;
            case "forward": session.BringForward(Items()); return true;
            case "backward": session.SendBackward(Items()); return true;
            case "transfer": session.PlaceItems(Quad(step.From!),Quad(step.Area!),Items()); return true;
            default: return false;
        }

        PdfPageItem Item() => step.Text == null ? session.Document.PageItems(step.At)[step.Index] : session.Document.PageItems(step.At).OfType<PdfTextItem>().First(i => i.Text.Contains(step.Text));

        PdfPageItem[] Items()
        {
            var items = session.Document.PageItems(step.At);
            // Lines below words go with their text, so the other half is what lies below (or above) the items of the first one now.
            int half = items.Count/2;
            if (step.Name is "half" or "end" && items.Count > 1)
            {
                Border = step.Name == "half" ? items[0] : items[^1];
                // Others like it that stay.
                Others = (step.Name == "half" ? items.Skip(half) : items.Take(items.Count-half)).Count(Met);
            }
            IEnumerable<PdfPageItem> Before(IEnumerable<PdfPageItem> all)
            {
                int left = Others;
                return all.TakeWhile(i => !Met(i) || left-- > 0);
            }
            bool Met(PdfPageItem item) => item.GetType() == Border?.GetType() && Numbers(item.Area).Zip(Numbers(Border.Area)).All(p => Math.Abs(p.First-p.Second) < .01);
            return step.Name switch
            {
                "*" => items.ToArray(), "text" => items.Where(i => i is PdfTextItem).ToArray(), "pictures" => items.Where(i => i is PdfPictureItem).ToArray(),
                "drawings" => items.Where(i => i is PdfDrawingItem).ToArray(), "half" => items.Take(half).ToArray(), "other half" => Before(items).ToArray(),
                "end" => items.Skip(items.Count-half).ToArray(), "other end" => Before(items.Reverse()).ToArray(), _ => step.Indices!.Select(i => items[i]).ToArray()
            };
        }

        static void Expect(PdfQuad area,double[]? expected)
        {
            if (expected != null && Numbers(area).Zip(Numbers(Quad(expected))).Any(p => Math.Abs(p.First-p.Second) > .01)) throw new InvalidDataException("The area is "+string.Join(' ',Numbers(area).Select(v => v.ToString("0.###",CultureInfo.InvariantCulture))));
        }
    }

    [ThreadStatic] static PdfPageItem? Border;
    [ThreadStatic] static int Others;

    // Left, top, width and height, or four corners.
    static PdfQuad Quad(double[] area) => area.Length == 4 ? PdfQuad.Of(new(area[0],area[1],area[2],area[3])) :
        new PdfQuad(new(area[0],area[1]),new(area[2],area[3]),new(area[4],area[5]),new(area[6],area[7]));

    static double[] Numbers(PdfQuad a) => [a.TopLeft.X,a.TopLeft.Y,a.TopRight.X,a.TopRight.Y,a.BottomLeft.X,a.BottomLeft.Y,a.BottomRight.X,a.BottomRight.Y];

    /// <summary>The items of the pages of a document.</summary>
    internal static int List(PdfDocument document,string[] pages)
    {
        using (document)
            foreach (int page in pages.Length != 0 ? pages.Select(int.Parse) : Enumerable.Range(1,document.PageCount))
                foreach (var item in document.PageItems(page))
                {
                    double[] Rounded(IEnumerable<double> values) => values.Select(v => Math.Round(v,2)).ToArray();
                    var visible = Rounded([item.Visible.Left,item.Visible.Top,item.Visible.Width,item.Visible.Height]);
                    var area = Rounded(Numbers(item.Area));
                    Console.WriteLine(JsonSerializer.Serialize(item switch
                    {
                        PdfTextItem text => new
                        {
                            Kind = "text",item.Page,item.Index,Area = area,Visible = visible,text.Text,Alignment = text.Alignment.ToString(),Lines = text.Lines.Select(l => Rounded(Numbers(l))),
                            Hidden = item.Hidden.ToString(),Runs = text.Runs.Select(r => new { r.Range.Start,r.Range.Length,r.Format.Font,r.Format.Size,r.Format.Bold,r.Format.Italic,r.Format.Underline,r.Format.StrikeOut,r.Format.Color }),
                            Places = text.Places.Areas(new(0,text.Text.Length)).Count
                        },
                        PdfPictureItem picture => new { Kind = "picture",item.Page,item.Index,Area = area,Visible = visible,Hidden = item.Hidden.ToString(),picture.Width,picture.Height,picture.Description },
                        PdfDrawingItem drawing => (object)new { Kind = "drawing",item.Page,item.Index,Area = area,Visible = visible,Hidden = item.Hidden.ToString(),drawing.Fill,drawing.Line,drawing.LineWidth,drawing.Patterned },
                        _ => throw new InvalidDataException("Unknown item.")
                    }));
                }
        return 0;
    }

    /// <summary>Write the pictures of a page into files.</summary>
    internal static int Pictures(PdfDocument document,int page,string folder)
    {
        using (document)
            foreach (var item in document.PageItems(page).OfType<PdfPictureItem>())
            {
                var picture = document.Picture(item);
                File.WriteAllBytes(Path.Combine(folder,$"{page}-{item.Index}{(picture.MediaType == "image/jpeg" ? ".jpg" : ".png")}"),picture.Data);
            }
        return 0;
    }

    // What a program can rely on when it changes a page. The first page has two paragraphs, a picture and a line, in this order.
    internal static int Contract(string source)
    {
        var checks = new Dictionary<string,bool>();
        using (var session = PdfEditSession.Open(source))
        {
            PdfPageItem[] Items() => session.Document.PageItems(1).ToArray();
            PdfPictureItem Shown() => Items().OfType<PdfPictureItem>().Single();
            var before = session.Document;
            var (first,second,picture,line) = ((PdfTextItem)Items()[0],(PdfTextItem)Items()[1],(PdfPictureItem)Items()[2],(PdfDrawingItem)Items()[3]);
            byte[] photo = session.Document.Picture(picture).Data;
            checks["places"] = Items().Select(i => (i.Page,i.Index)).SequenceEqual([(1,0),(1,1),(1,2),(1,3)]);

            // What changes nothing leaves no step.
            session.DeleteItems();
            session.MoveItems(0,0,first);
            session.ChangeText(first,first.Text);
            session.ReplaceText(first,new(4,5),first.Text.Substring(4,5));
            session.PlaceItem(picture,picture.Area);
            checks["nothing"] = !session.Changed && ReferenceEquals(before,session.Document) && session.ReplaceText("nobody wrote this","x") == 0;

            Refused<ArgumentOutOfRangeException>("pages",() => session.AddText(9,"x",new PdfPoint(1,1)),() => session.AddPicture(0,photo,picture.Area),() => session.ReplaceText(9,new(0,1),"x"),() => session.ReplaceText("a","b",pages:[9]));
            Refused<ArgumentOutOfRangeException>("ranges",() => session.ReplaceText(1,new(0,100_000),"x"),() => session.ReplaceText(first,new(-1,1),"x"),() => session.FormatText(first,new(first.Text.Length,1),new() { Bold = true }));
            Refused<ArgumentException>("texts",() => session.AddText(1," ",new PdfPoint(1,1)),() => session.ReplaceText("","x"),() => session.ChangeText(first,null!),() => session.FormatText(first,new() { Size = -1 }),
                () => session.AddText(1,"x",new PdfPoint(1,1),new() { Size = 0 }),() => session.FormatText(first,new(0,0),new() { Bold = true }));
            Refused<ArgumentException>("areas",() => session.AddPicture(1,photo,new PdfViewBox(double.NaN,0,1,1)),() => session.PlaceItem(picture,new PdfViewBox(10,10,0,10)),() => session.AddText(1,"x",new PdfViewBox(10,10,0,10)),
                () => session.PlaceItem(picture,new(new(0,0),new(10,0),new(0,10),new(50,50))),() => session.MoveItems(double.PositiveInfinity,0,picture));
            Refused<InvalidDataException>("picture",() => session.AddPicture(1,[1,2,3],picture.Area),() => session.ReplacePicture(picture,[]));
            Refused<ArgumentException>("options",() => session.AddPicture(1,photo,picture.Area,new() { Opacity = 0 }),() => session.ReplacePicture(picture,photo,options:new() { Behind = true }),() => session.CropPicture(picture,.5,0,.5,0));
            Refused<ArgumentException>("items",() => session.DeleteItems(new PdfPictureItem(picture.Area,1,1)),() => session.DeleteItems(picture,null!));
            Refused<InvalidOperationException>("other item",() => session.DescribePicture(picture with { Area = picture.Area.Moved(1,0) },"x"));
            session.CancellationToken = new(true);
            Refused<OperationCanceledException>("cancelled",() => session.DeleteItems(picture),() => session.ReplaceText("a","b"));
            session.CancellationToken = default;
            checks["untouched"] = ReferenceEquals(before,session.Document) && session.Steps.Count == 0;

            // An item stays valid as long as it is what it was, also when others have changed.
            session.MoveItems(0,-20,picture);
            session.ReplaceText(first,new(0,3),"This");
            Refused<InvalidOperationException>("stale",() => session.DeleteItems(picture),() => session.ChangeText(first,"x"));
            session.DeleteItems(line);
            session.FormatText(second,new() { Bold = true });
            checks["steps"] = session.Steps is ["Format text","Delete drawing","Replace text","Move picture"] && Items().Length == 3 && ((PdfTextItem)Items()[1]).Runs.All(r => r.Format.Bold);
            while (session.Undo()) { }
            checks["undone"] = !session.Changed && Items().Select(i => (i.Page,i.Index,i.Area,i.Visible,i.Hidden)).SequenceEqual(new PdfPageItem[] { first,second,picture,line }.Select(i => (i.Page,i.Index,i.Area,i.Visible,i.Hidden)));
            session.DeleteItems(picture,first);
            checks["again"] = session.Steps is ["Delete items"] && Items() is [PdfTextItem,PdfDrawingItem];

            // The areas come back from what adds something.
            var text = session.AddText(1,"New",new PdfPoint(30,200),new() { Size = 20 });
            var added = session.AddPicture(1,photo,new PdfViewBox(100,200,80,0));
            checks["added"] = Items() is [_,_,PdfTextItem { Text:"New" } now,PdfPictureItem shown] && Near(shown.Area,added) && Near(added,new PdfViewBox(100,200,80,40)) &&
                text.TopLeft == new PdfPoint(30,200) && text.Contains(new(now.Area.TopLeft.X+1,now.Area.TopLeft.Y+1));
            var turned = Shown().Area.Turned(90);
            session.PlaceItem(Shown(),turned);
            checks["placed"] = Near(Shown().Area,turned) && Near(turned.Bounds,new PdfViewBox(120,180,40,80)) && turned.Contains(new(140,185)) && !turned.Contains(new(105,220));
            session.PlaceItem(Shown(),turned.Mirrored().Scaled(.5));
            checks["mirrored"] = Near(Shown().Area,turned.Mirrored().Scaled(.5));
        }
        Console.WriteLine(JsonSerializer.Serialize(checks));
        return 0;

        void Refused<T>(string name,params Action[] actions) where T : Exception
        {
            for (int i = 0; i < actions.Length; i++) checks[$"{name} {i+1}"] = EditCheck.Throws<T>(actions[i]);
        }

        static bool Near(PdfQuad a,PdfQuad b) => Numbers(a).Zip(Numbers(b)).All(p => Math.Abs(p.First-p.Second) < .01);
    }

    // A part of the text of a page, by its place or by what it says.
    static PdfTextRange Range(PdfEditSession session,EditCheck.Change step)
    {
        if (step.Text == null) return new(step.First,step.Last);
        var found = Regex.Match(session.Document.Text(step.At),string.Join(@"\s+",step.Text.Split(' ').Select(Regex.Escape)));
        return found.Success ? new(found.Index+step.First,step.Last > 0 ? step.Last : found.Length) : throw new InvalidDataException("The page does not say this: "+step.Text);
    }

    /// <summary>What the engine takes for paragraphs, for looking at it.</summary>
    internal static int Paragraphs(string[] args)
    {
        using var document = PdfDocument.Open(args[1],args.Length > 3 ? args[3] : null);
        foreach (int page in args.Length > 2 ? args[2].Split(',').Select(int.Parse) : Enumerable.Range(1,document.PageCount))
        {
            var reading = Read(document,page);
            Console.WriteLine($"== {page}: {reading.Letters.Count} letters, {reading.Lines.Count} lines, {reading.Paragraphs.Count} paragraphs");
            foreach (var p in reading.Paragraphs)
            {
                var first = p.Lines[0];
                Console.WriteLine($"{p.Order,3} {p.Alignment.ToString()[..1]}{(p.Cell ? "c" : " ")}{(p.Below == null ? " " : "v")} {p.Lines.Count,2} x {N(first.From)}..{N(first.To)} left {N(p.Left)} right {N(p.Right)} y {N(-first.Level)} step {N(p.Step)} size {N(first.Size)} | {reading.Say(p).Text}");
            }
        }
        return 0;
    }

    /// <summary>How often lines that the tags of a document put into the same element, or into different ones, are found to belong
    /// together without the tags.</summary>
    internal static int Compare(string[] args)
    {
        bool all = args.Contains("--all");
        int right = 0, split = 0, joined = 0, joins = 0;
        using var document = PdfDocument.Open(args[1]);
        var tags = document.Tags;
        for (int page = 1; page <= Math.Min(document.PageCount,40); page++)
        {
            var plain = Read(document,page,false);
            var known = Read(document,page);
            if (!document.PageText(page).Text.StartsWith(known.Text,StringComparison.Ordinal)) Console.WriteLine($"TEXT {page} differs");
            if (known.Lines.Count != plain.Lines.Count) { Console.WriteLine($"{page}: lines differ"); continue; }
            foreach (var p in plain.Paragraphs)
            {
                for (int i = 0; i < p.Lines.Count; i++)
                {
                    var a = p.Lines[i];
                    var b = i+1 < p.Lines.Count ? p.Lines[i+1] : p.Below?.Lines[0];
                    if (b == null) continue;
                    var (one,two) = (known.ElementOf(known.Lines[a.Order]),known.ElementOf(known.Lines[b.Order]));
                    if (one == null || two == null) continue;
                    bool together = i+1 < p.Lines.Count, truth = one == two;
                    if (truth) joins++;
                    if (together == truth) { right++; continue; }
                    if (truth) split++; else joined++;
                    if (all) Console.WriteLine($"{(truth ? "SPLIT " : "JOINED")} {page} [{Short(a)}] / [{Short(b)}]");
                }
            }
        }
        Console.WriteLine($"right {right} split {split} joined {joined} joins {joins} {Path.GetFileName(args[1])}");
        return 0;

        static string Short(FreeSlate.Pdf.PageReading.Line line)
        {
            string text = string.Concat(line.Read.Select(l => l.Text.Length == 0 ? "?" : l.Text));
            return text.Length > 90 ? text[..40]+" … "+text[^45..] : text;
        }
    }
}
