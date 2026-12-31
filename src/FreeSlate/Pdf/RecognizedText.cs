using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Text;

namespace FreeSlate;

// 9.3.6. Text that nobody sees lies over its picture, so that it can be searched, selected and read aloud.
public sealed partial class PdfDocument
{
    /// <summary>Lay recognized text over the pages. Its places are points of the pages as they are shown.</summary>
    internal void BuildRecognizedText(ObjectPlan plan,IReadOnlyList<PdfRecognizedPage> read,CancellationToken token)
    {
        RequireContentChange();
        var font = new SilentFont(plan);
        var tags = IsTagged ? PdfFile.StructureEditor.Open(new(file,plan),file.ReferenceTo(file.Catalog)) : null;
        var all = pages.Select(p => file.ReferenceTo(p.Page)).ToArray();
        foreach (var (number,lines) in read)
        {
            token.ThrowIfCancellationRequested();
            var words = lines.Select(l => l.Words.Where(w => !string.IsNullOrWhiteSpace(w.Text)).Select(w => (w.Text,Strip:Strip.Of(w.Area))).Where(w => w.Strip.Long > 0 && w.Strip.High > 0).ToArray()).Where(l => l.Length != 0).ToArray();
            if (words.Length == 0) continue;
            using var part = file.Part();
            var page = Page(number);
            var id = file.ReferenceTo(page.Page);
            // The tags have changed the page if it is the first text on it.
            var paragraphs = tags == null ? [words] : Paragraphs(words);
            var reader = Reader(page,token);
            var content = reader.PageProgram().Program;
            int next = 0;
            if (tags != null)
            {
                next = Math.Max(reader.NextContent(content,page.Resources,token),tags.Contents(id));
                tags.AddContents(all,number-1,"P",[.. Enumerable.Range(next,paragraphs.Count)]);
            }
            var overlay = new PageOverlay(new(file,plan),id,page.Resources);
            var program = overlay.Over.Append("q\nBT\n3 Tr\n");
            string name = overlay.Use("Font",font.Reference,"F");
            var space = page.Transform.Invert();
            foreach (var paragraph in paragraphs)
            {
                if (tags != null) program.Append("/P <</MCID ").Append(next++).Append(">> BDC\n");
                foreach (var line in paragraph) font.Show(program,name,line,space);
                if (tags != null) program.Append("EMC\n");
            }
            program.Append("ET\nQ\n");
            overlay.Write(content == null ? null : reader.Isolation(content,page.Resources,token));
            Outdated(new(file,plan),page);
        }
        tags?.Write();
        font.Finish();
    }

    /// <summary>A place that can be turned: its upper left corner, the direction of its text, and its size.</summary>
    readonly record struct Strip(double X,double Y,double Right,double Down,double Long,double High)
    {
        internal static Strip Of(PdfQuad area)
        {
            double x = (area.TopRight.X-area.TopLeft.X+area.BottomRight.X-area.BottomLeft.X)/2, y = (area.TopRight.Y-area.TopLeft.Y+area.BottomRight.Y-area.BottomLeft.Y)/2;
            double wide = double.Hypot(x,y), high = double.Hypot(area.BottomLeft.X-area.TopLeft.X,area.BottomLeft.Y-area.TopLeft.Y);
            return wide < 1e-6 || !(wide+high < 1e6) ? default : new(area.TopLeft.X,area.TopLeft.Y,x/wide,y/wide,wide,high);
        }

        /// <summary>How far a point is along the direction of this place, and how far below it.</summary>
        internal (double Along,double Below) At(double x,double y) => ((x-X)*Right+(y-Y)*Down,(y-Y)*Right-(x-X)*Down);
    }

    // Lines that stand below each other and have the same size are read as one text.
    static List<(string Text,Strip Strip)[][]> Paragraphs((string Text,Strip Strip)[][] lines)
    {
        var result = new List<List<(string,Strip)[]>>();
        // The sides of the paragraph so far, seen from the beginning of its last line.
        double from = 0, to = 0;
        for (int i = 0; i < lines.Length; i++)
        {
            var own = lines[i][0].Strip;
            bool backwards = Backwards(lines[i][0].Text);
            double last = Sides(own,lines[i]).End;
            if (i > 0)
            {
                var before = lines[i-1][0].Strip;
                double below = own.At(before.X,before.Y).Below;
                var (along,end) = Sides(own,lines[i-1]);
                double high = own.High, left = Math.Min(0,along+from), right = Math.Max(last,along+to);
                bool near = own.Right*before.Right+own.Down*before.Down > .999 && high < 1.25*before.High && before.High < 1.25*high && below < -.5*high && below > -1.9*high && backwards == Backwards(lines[i-1][0].Text);
                // The line before ends early only at the end of a paragraph, and the first line of the next one can be moved in.
                if (near && along > -1.2*high && along < 4*high && end > right-Math.Max(4*high,.12*(right-left)))
                {
                    result[^1].Add(lines[i]);
                    (from,to) = (left,right);
                    continue;
                }
            }
            result.Add([lines[i]]);
            (from,to) = (0,last);

            // Where a line begins and where it ends in the direction of reading, from the beginning of the present one.
            (double Start,double End) Sides(Strip own,(string,Strip)[] line)
            {
                var words = line.Select(w => own.At(w.Item2.X,w.Item2.Y).Along is var x && backwards ? (Start:own.Long-x-w.Item2.Long,End:own.Long-x) : (Start:x,End:x+w.Item2.Long)).ToArray();
                return (words[0].Start,words.Max(w => w.End));
            }
        }
        return [.. result.Select(p => p.ToArray())];
    }

    // Whether a word is read from right to left, which its first letter with a direction tells.
    static bool Backwards(string word)
    {
        foreach (var rune in word.EnumerateRunes())
            if (Bidi.Classify(rune.Value) is var type and (Bidi.Type.L or Bidi.Type.R or Bidi.Type.AL)) return type != Bidi.Type.L;
        return false;
    }

    /// <summary>9.9. A font whose letters are as wide as those of other fonts but show nothing.</summary>
    sealed class SilentFont(ObjectPlan plan)
    {
        internal const string Name = "RecognizedText";
        const int Ascent = 800, Descent = 200;
        readonly Dictionary<string,int> codes = new(StringComparer.Ordinal);
        readonly List<int> widths = [500];
        readonly Dict definition = [];
        Reference? reference;

        internal Reference Reference => reference ??= plan.Add(definition);

        int Code(string letter)
        {
            if (codes.TryGetValue(letter,out int code)) return code;
            if (widths.Count > 65_000) throw new InvalidDataException("The text has too many different letters.");
            codes[letter] = widths.Count;
            widths.Add(Width(letter));
            return widths.Count-1;
        }

        // The widths of Helvetica, which hardly differ from those of most other fonts in relation to each other.
        static int Width(string letter)
        {
            var c = letter.EnumerateRunes().First();
            if (c.Value > 126 && letter.Normalize(NormalizationForm.FormD) is [> ' ' and < '\u007f' and var bare,..]) c = new(bare);
            if (c.Value is >= ' ' and <= '~') return PdfFontTables.StandardWidth("Helvetica",PdfFontTables.WinAnsi[c.Value]);
            return c.Value is 'ß' ? 611 : c.Value is >= 0x2e80 and < 0xa4d0 or >= 0xac00 and < 0xd7b0 or >= 0xf900 and < 0xfb00 or >= 0xff00 and < 0xff61 or >= 0x20000 ? 1000 : 556;
        }

        /// <summary>Write the words of a line, each exactly over its place, with a space between them.</summary>
        /// <param name="space">From the page as it is shown to its own space.</param>
        internal void Show(StringBuilder program,string font,(string Text,Strip Strip)[] line,Matrix space)
        {
            // All words of a line stand on the same line and have the same size.
            double high = line.Select(w => w.Strip.High).Order().ElementAt(line.Length/2);
            var own = line[0].Strip;
            double low = line.Select(w => own.At(w.Strip.X,w.Strip.Y).Below+w.Strip.High).Order().ElementAt(line.Length/2);
            // From the em of a letter that stands on the line.
            var place = space.Then(new(high*own.Right,high*own.Down,high*own.Down,-high*own.Right,own.X-low*own.Down,own.Y+low*own.Right)).Then(Matrix.Translate(0,Descent/1000d));
            double size = double.Hypot(place.C,place.D);
            program.Append(font).Append(' ').Append(PageOverlay.Number(Math.Round(size,2))).Append(" Tf\n");
            size = Math.Max(.01,Math.Round(size,2));
            // Where the next letter would stand, and the word before.
            double? pen = null;
            (double From,double To) last = default;
            foreach (var (text,strip) in line)
            {
                double from = own.At(strip.X,strip.Y).Along/high, to = from+strip.Long/high;
                var letters = Letters(text);
                if (letters.Length == 0) continue;
                if (pen != null)
                {
                    // The space fills the gap between two words, so that whoever selects the line selects all of it.
                    bool after = from+to > last.From+last.To;
                    double gap = after ? from-last.To : last.From-to;
                    gap = gap >= 5 ? .3 : Math.Max(gap,.01);
                    Write(after ? last.To : last.From-gap,gap,[Code(" ")],false);
                }
                double natural = letters.Sum(l => widths[l.Code]), scale = (to-from)/natural;
                // Which letters stand to the left of each one.
                var starts = new double[letters.Length];
                double wide = 0;
                foreach (int i in Bidi.Reorder([.. letters.Select(l => l.Level)])) (starts[i],wide) = (wide,wide+widths[letters[i].Code]);
                for (int i = 0, next; i < letters.Length; i = next)
                {
                    for (next = i+1; next < letters.Length && letters[next].Level == letters[i].Level;) next++;
                    int[] run = [.. letters[i..next].Select(l => l.Code)];
                    Write(from+scale*starts[i..next].Min(),scale*run.Sum(l => widths[l]),run,letters[i].Level%2 != 0);
                }
                last = (from,to);
            }

            void Write(double from,double wide,int[] codes,bool backwards)
            {
                if (pen is not { } at || Math.Abs(at-from) > 1e-4) program.Append(PageOverlay.Numbers(place.Then(new(1/size,0,0,1/size,from,0)))).Append(" Tm\n");
                program.Append(PageOverlay.Number(Math.Round(100*Math.Clamp(wide*1000/codes.Sum(c => widths[c]),.01,100),3))).Append(" Tz\n");
                // 14.8.2.5.3. Most programs that read text expect the letters of a word from left to right, however it is read.
                backwards &= codes.Length > 1;
                if (backwards) program.Append("/ReversedChars BMC\n");
                program.Append('<').Append(string.Concat((backwards ? codes.Reverse() : codes).Select(c => c.ToString("X4",CultureInfo.InvariantCulture)))).Append("> Tj\n");
                if (backwards) program.Append("EMC\n");
                pen = from+wide;
            }
        }

        // What somebody takes for one letter has one place, also if it consists of several characters. Its level says in which direction
        // it is read.
        (int Code,byte Level)[] Letters(string text)
        {
            var letters = new List<(int,byte)>();
            var levels = Bidi.HasRightToLeft(text) ? Bidi.Levels(text,Backwards(text)) : null;
            for (var parts = StringInfo.GetTextElementEnumerator(text); parts.MoveNext();)
            {
                string letter = parts.GetTextElement();
                if (!string.IsNullOrWhiteSpace(letter) && !char.IsControl(letter[0])) letters.Add((Code(letter),levels?[parts.ElementIndex] ?? 0));
            }
            return [.. letters];
        }

        internal void Finish()
        {
            if (reference == null) return;
            var program = Program();
            var descriptor = new Dict
            {
                ["Type"] = "FontDescriptor",["FontName"] = Name,["Flags"] = 4,["FontBBox"] = new object?[] { 0,-Descent,1000,Ascent },["ItalicAngle"] = 0,
                ["Ascent"] = Ascent,["Descent"] = -Descent,["CapHeight"] = 720,["StemV"] = 80,
                ["FontFile2"] = plan.Add(PageOverlay.Stream(program,new() { ["Length1"] = program.Length }))
            };
            var child = new Dict
            {
                ["Type"] = "Font",["Subtype"] = "CIDFontType2",["BaseFont"] = Name,
                ["CIDSystemInfo"] = new Dict { ["Registry"] = "Adobe"u8.ToArray(),["Ordering"] = "Identity"u8.ToArray(),["Supplement"] = 0 },
                ["FontDescriptor"] = plan.Add(descriptor),["W"] = new object?[] { 0,widths.Select(w => (object?)w).ToArray() },["CIDToGIDMap"] = "Identity"
            };
            definition["Type"] = "Font";
            definition["Subtype"] = "Type0";
            definition["BaseFont"] = Name;
            definition["Encoding"] = "Identity-H";
            definition["DescendantFonts"] = new object?[] { plan.Add(child) };
            definition["ToUnicode"] = plan.Add(PageOverlay.Stream(Encoding.ASCII.GetBytes(Typesetter.Meanings(codes.Select(c => ((uint)c.Value,c.Key))))));
        }

        // The tables that a TrueType font in a PDF file needs. An outline goes from the lower left corner of its letter to the upper right
        // one and back: it encloses nothing, but programs that go by the box of an outline find the letter.
        byte[] Program()
        {
            const int one = 24;
            int count = widths.Count;
            // OpenType 1.9: head, hhea, maxp, hmtx, loca, glyf.
            var head = Table(54,(0,1),(4,1),(12,0x5f0f),(14,0x3cf5),(16,3),(18,1000),(38,-Descent),(40,1000),(42,Ascent),(46,8),(48,2),(50,1));
            var hhea = Table(36,(0,1),(4,Ascent),(6,-Descent),(10,widths.Max()),(16,1000),(18,1),(34,count));
            var maxp = Table(32,(0,1),(4,count),(6,2),(8,1),(14,2));
            var hmtx = Table(4*count,[.. widths.Select((w,i) => (4*i,w))]);
            var loca = Table(4*(count+1),[.. Enumerable.Range(0,count+1).SelectMany(i => new[] { (4*i,i*one>>16),(4*i+2,i*one) })]);
            // One contour with two points on it: its box, its last point, no instructions, two flags, and the steps across and up.
            var glyf = Table(one*count,[.. widths.SelectMany((w,i) => new[] { (0,1),(4,-Descent),(6,w),(8,Ascent),(10,1),(14,0x0101),(18,w),(20,-Descent),(22,Ascent+Descent) }.Select(v => (i*one+v.Item1,v.Item2)))]);
            return TrueTypeCutting.Written([0,1,0,0],[("head",0,head),("hhea",1,hhea),("maxp",2,maxp),("hmtx",3,hmtx),("loca",4,loca),("glyf",5,glyf)]);

            static byte[] Table(int length,params ReadOnlySpan<(int At,int Value)> values)
            {
                var table = new byte[length];
                foreach (var (at,value) in values) BinaryPrimitives.WriteUInt16BigEndian(table.AsSpan(at),unchecked((ushort)value));
                return table;
            }
        }
    }
}
