using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>What a page has that can be different in another version.</summary>
        /// <param name="pictures">What the pictures of the document are known by.</param>
        internal ComparedSheet ReadForComparison(int number,PdfComparisonOptions options,Dictionary<Dict,string> pictures,CancellationToken token)
        {
            using var part = file.Part();
            var page = Page(number);
            var reader = ContentReader(page,token,forms:true);
            reader.TracePage();
            var reading = ReadLines(reader,page,token);
            var result = new ComparedSheet(this,number,page.Width,page.Height,PageLabel(number));
            var lines = reading.Underlining();
            foreach (var (item,paragraph,run,mark) in ReadItems(number,page,reader,reading,token).Entries)
            {
                token.ThrowIfCancellationRequested();
                result.Scanned |= item.Hidden == PdfHiddenData.RecognizedText;
                if (item.Hidden is not (PdfHiddenData.None or PdfHiddenData.RecognizedText) && !options.Hidden) continue;
                switch (item)
                {
                    case PdfTextItem text: result.Blocks.Add(new(result,text,Paginated(paragraph!),options.MatchCase)); break;
                    case PdfPictureItem picture:
                        var (image,resources,tint) = (((ContentTrace.ImageMark)mark!).Image,run!.Resources,mark.Fills is { Pattern:null } paint ? paint.Color : 0xff000000);
                        if (!pictures.TryGetValue(image,out var key)) pictures[image] = key = Reader(page,token).PictureKey(image,resources);
                        // One that is only a shape has the color of its place.
                        if (file.Resolve(image.Get("ImageMask")) is true) key += tint;
                        result.Pictures.Add(new(result,picture) { Key = key,Look = () => PictureLook(page,image,resources,tint,token) });
                        break;
                    case PdfDrawingItem drawing when mark is not ContentTrace.PathMark path || !lines.Contains(path):
                        result.Drawings.Add(new(result,drawing) { Form = (mark as ContentTrace.PathMark)?.Form });
                        break;
                }
            }
            return result;
        }

        // 14.8.2.2.2. Whether the document says itself that it is a header or a footer.
        bool Paginated(PageReading.Paragraph paragraph)
        {
            for (var part = paragraph.Lines[0].Letters.Find(l => !l.Blank)?.Mark.Within; part != null; part = part.Outer)
                if (part.Tag == "Artifact" && file.Name(part.Properties?.Get("Type")) == "Pagination" && file.Name(part.Properties?.Get("Subtype")) is not ("Watermark" or "Background")) return true;
            return false;
        }

        // How a picture looks from far away, on white paper.
        byte[]? PictureLook(PdfPage page,Dict image,Dict resources,uint tint,CancellationToken token)
        {
            const int side = ComparedThing.Side;
            using var part = file.Part();
            try
            {
                var (width,height,rgba) = Reader(page,token).Colored(image,resources,tint);
                var sums = new double[side*side*3];
                var counts = new int[side*side];
                // Every pixel of a small picture, and enough of a large one.
                int across = Math.Max(1,width/600), down = Math.Max(1,height/600);
                for (int y = 0; y < height; y += down)
                    for (int x = 0; x < width; x += across)
                    {
                        int at = (y*width+x)*4, cell = (int)((long)y*side/height)*side+(int)((long)x*side/width);
                        double seen = rgba[at+3]/255d;
                        for (int c = 0; c < 3; c++) sums[cell*3+c] += rgba[at+c]*seen+255*(1-seen);
                        counts[cell]++;
                    }
                var result = new byte[sums.Length];
                for (int i = 0; i < result.Length; i++) result[i] = (byte)Math.Round(sums[i]/Math.Max(1,counts[i/3]));
                return result;
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { return null; }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        /// <summary>What a picture is known by, wherever it is stored.</summary>
        internal string PictureKey(Dict image,Dict resources)
        {
            var said = new StringBuilder();
            foreach (var picture in new[] { image,Masks(image).Mask })
            {
                if (picture == null) continue;
                foreach (string entry in new[] { "Width","Height","BitsPerComponent","ImageMask","Decode","Filter","SMaskInData","Mask" })
                    if (picture.Get(entry) is { } value && file.Resolve(value) is not Dict) Say(value,0);
                Say(ImageSpace(picture,resources),0);
                Say(picture.Get("DecodeParms"),0);
                said.Append(Convert.ToHexString(SHA256.HashData(picture.Stream ?? [])));
            }
            return said.ToString();

            void Say(object? value,int depth)
            {
                if (depth > 6) return;
                switch (file.Resolve(value))
                {
                    case object?[] list:
                        foreach (var item in list) Say(item,depth+1);
                        break;
                    case byte[] text: said.Append(Convert.ToHexString(text)); break;
                    case Dict entry:
                        foreach (var (name,item) in entry.OrderBy(e => e.Key,StringComparer.Ordinal))
                            if (name is not ("Length" or "Metadata"))
                            {
                                said.Append(name);
                                Say(item,depth+1);
                            }
                        if (entry.Stream != null) said.Append(Convert.ToHexString(SHA256.HashData(entry.Stream)));
                        break;
                    case { } simple: said.Append(System.Globalization.CultureInfo.InvariantCulture,$"{simple} "); break;
                }
                said.Append(';');
            }
        }
    }

    /// <summary>A page of one of two versions.</summary>
    sealed class ComparedSheet(PdfDocument document,int number,double width,double height,string label)
    {
        internal readonly PdfDocument Document = document;
        internal readonly int Number = number;
        internal readonly double Width = width, Height = height;
        /// <summary>What programs call the page.</summary>
        internal readonly string Label = label;
        internal readonly List<ComparedBlock> Blocks = [];
        internal readonly List<ComparedThing> Pictures = [], Drawings = [];
        /// <summary>Whether its text has been recognized on a picture.</summary>
        internal bool Scanned;

        /// <summary>The page it is in the other version.</summary>
        internal ComparedSheet? Mate;
        /// <summary>How much both have in common, from 0 to 1.</summary>
        internal float Sure;
        internal bool Moved;
        /// <summary>Whether the page as a whole has come or has gone, with everything on it.</summary>
        internal bool Whole;
        /// <summary>Its place among the pages of both versions.</summary>
        internal int Order;
        internal bool Changed;
    }

    /// <summary>A paragraph.</summary>
    sealed class ComparedBlock
    {
        internal readonly ComparedSheet Sheet;
        internal readonly PdfTextItem Item;
        internal readonly List<ComparedWord> Words = [];
        /// <summary>What it says, without spaces.</summary>
        internal readonly string Key;
        internal readonly (double X,double Y,double R,double T) Box;
        /// <summary>Whether it is a header or a footer.</summary>
        internal bool Running;
        /// <summary>The paragraph it is in the other version, if that does not follow the same text.</summary>
        internal ComparedBlock? Mate;

        internal ComparedBlock(ComparedSheet sheet,PdfTextItem item,bool running,bool matchCase)
        {
            (Sheet,Item,Running) = (sheet,item,running);
            var box = item.Area.Bounds;
            Box = (box.Left,box.Top,box.Left+box.Width,box.Top+box.Height);
            string text = item.Text;
            int run = 0;
            foreach (var (start,end) in Joined(text))
            {
                while (run+1 < item.Runs.Count && item.Runs[run].Range.End <= start) run++;
                // The dots that lead to a page number. How many there are depends on what stands before them.
                bool leads = end == start+1 && char.IsPunctuation(text[start]) && Words.Count >= 3 && Words.TakeLast(3).All(w => w.Key.Length == 1 && w.Key[0] == text[start]);
                if (leads || Words.Count != 0 && Words[^1].Key == Leader && text[start] == text[Words[^1].Start])
                {
                    if (leads) Words.RemoveRange(Words.Count-2,2);
                    var first = Words[^1];
                    Words[^1] = new(this,first.Index,first.Start,end,Leader) { Format = first.Format };
                    continue;
                }
                Words.Add(new(this,Words.Count,start,end,Plain(text[start..end],matchCase)) { Format = item.Runs.ElementAtOrDefault(run)?.Format });
            }
            Key = string.Concat(Words.Select(w => w.Key+" "));
        }

        // "3/12" in a header are two numbers, the one of the page and that of all pages.
        internal void Part()
        {
            string count = Sheet.Document.PageCount.ToString(CultureInfo.InvariantCulture);
            int at = Words.FindIndex(w => w.Key.Length > count.Length+1 && w.Key.EndsWith("/"+count,StringComparison.Ordinal) && w.Key.AsSpan(0,w.Key.Length-count.Length-1).IndexOfAnyExceptInRange('0','9') < 0);
            if (at < 0) return;
            var words = Words.ToArray();
            Words.Clear();
            for (int i = 0; i < words.Length; i++)
            {
                var word = words[i];
                if (i == at && Item.Text.LastIndexOf('/',word.End-1,word.End-word.Start) is >= 0 and var middle)
                {
                    Words.Add(new(this,Words.Count,word.Start,middle,word.Key[..^(count.Length+1)]) { Format = word.Format });
                    Words.Add(new(this,Words.Count,middle+1,word.End,count) { Format = word.Format });
                }
                else Words.Add(new(this,Words.Count,word.Start,word.End,word.Key) { Format = word.Format });
            }
        }

        const string Leader = "\u2026\u2026";

        // The words of a text without the spaces between them. A number is one word, with its points and commas.
        static IEnumerable<(int Start,int End)> Joined(string text)
        {
            (int Start,int End)? open = null;
            var words = TextDifference.Words(text);
            for (int i = 0; i < words.Count; i++)
            {
                var (start,end) = words[i];
                if (char.IsWhiteSpace(text[start])) continue;
                if (open is var (first,last))
                {
                    if (last == start && char.IsDigit(text[last-1]) && text[start] is '.' or ',' or ':' or '/' or '\'' or '’' && i+1 < words.Count && words[i+1].Start == end && char.IsDigit(text[end]))
                    {
                        open = (first,words[++i].End);
                        continue;
                    }
                    yield return (first,last);
                }
                open = (start,end);
            }
            if (open is { } rest) yield return rest;
        }

        // Signs that only look like others are the same.
        static string Plain(string text,bool matchCase)
        {
            if (text.AsSpan().ContainsAnyExceptInRange('\0','\u007f'))
            {
                if (text.AsSpan().ContainsAnyInRange('\ufb00','\ufb06')) text = text.Normalize(NormalizationForm.FormKC);
                text = text.Replace("\u00ad","").Replace('\u2010','-').Replace('\u2011','-').Normalize(NormalizationForm.FormC);
            }
            return matchCase ? text : text.ToUpperInvariant();
        }
    }

    sealed class ComparedWord(ComparedBlock block,int index,int start,int end,string key)
    {
        internal readonly ComparedBlock Block = block;
        internal readonly int Index = index, Start = start, End = end;
        internal string Key = key;
        internal PdfTextFormat? Format;
        /// <summary>The same word in the other version.</summary>
        internal ComparedWord? Mate;
        internal (double X,double Y) Place => Block.Item.Places.Areas(new(Start,End-Start)) is [var area,..] ? (area.TopLeft.X,area.TopLeft.Y) : (Block.Box.X,Block.Box.Y);
        internal (double X,double Y) Middle => Block.Item.Places.Areas(new(Start,End-Start)) is [{ Bounds:var b },..] ? (b.Left+b.Width/2,b.Top+b.Height/2) : (Block.Box.X,Block.Box.Y);
    }

    /// <summary>A picture or a drawing.</summary>
    sealed class ComparedThing(ComparedSheet sheet,PdfPageItem item)
    {
        internal const int Side = 16;

        internal readonly ComparedSheet Sheet = sheet;
        internal readonly PdfPageItem Item = item;
        internal readonly (double X,double Y,double R,double T) Box = item.Area.Bounds is var b ? (b.Left,b.Top,b.Left+b.Width,b.Top+b.Height) : default;
        internal string Key = "";
        internal ContentTrace.Form? Form;
        /// <summary>A picture from far away: its colors in a few squares.</summary>
        internal Func<byte[]?>? Look;
        byte[]? look;
        bool looked;
        internal ComparedThing? Mate;

        /// <summary>Whether two pictures show the same, although they are stored in different ways.</summary>
        internal bool Alike(ComparedThing other)
        {
            var (a,b) = (Seen(),other.Seen());
            if (a == null || b == null) return false;
            int sum = 0, most = 0;
            for (int i = 0; i < a.Length; i++)
            {
                int apart = Math.Abs(a[i]-b[i]);
                (sum,most) = (sum+apart,Math.Max(most,apart));
            }
            return sum <= 3*a.Length && most <= 28;
        }

        byte[]? Seen()
        {
            if (!looked) (look,looked) = (Look?.Invoke(),true);
            return look;
        }
    }
}
