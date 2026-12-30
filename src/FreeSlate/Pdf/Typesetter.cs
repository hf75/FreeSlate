using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate
{
    public enum PdfTextAlignment { Left, Center, Right, Justify }

    /// <summary>What a text looks like that is written into a PDF file: in a text box, a header, a watermark or
    /// anywhere else on a page. All lengths are in points. The letters that are used are embedded in the file.</summary>
    public sealed record PdfTextFormat
    {
        /// <summary>The family of the font, one that is installed. Where it is
        /// missing or must not be embedded, and for letters it does not have, another one takes its place.</summary>
        public string Font { get; init; } = "Arial";
        public double Size { get; init; } = 12;
        public bool Bold { get; init; }
        public bool Italic { get; init; }
        public bool Underline { get; init; }
        public bool StrikeOut { get; init; }

        /// <summary>The color as 0xRRGGBB, black without one.</summary>
        public uint Color { get; init; }
        public PdfTextAlignment Alignment { get; init; }

        /// <summary>The distance of the lines, as a multiple of what the font says.</summary>
        public double LineSpacing { get; init; } = 1;

        /// <summary>What is added to the width of every character.</summary>
        public double LetterSpacing { get; init; }

        internal void Check(string argument)
        {
            if (string.IsNullOrWhiteSpace(Font) || !(Size is >= 0 and <= 10_000) || Color > 0xffffff || !Enum.IsDefined(Alignment) ||
                !(LineSpacing is > 0 and <= 100) || !(Math.Abs(LetterSpacing) <= 1000))
                throw new ArgumentException("Invalid text format.",argument);
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>Text that is added to a file: broken into lines, shaped, and shown with the letters of its fonts
    /// embedded. One of these serves everything that is written in one step, so that it shares the fonts.</summary>
    /// <param name="written">The fonts of earlier steps, if they can get more letters.</param>
    sealed class Typesetter(PdfFile.PlannedObjects objects,WrittenFonts? written)
    {
        // Slanted by as much as most italic faces are, and stroked by as much as Windows widens a missing bold face.
        const double Slant = .2126, Embolden = 1/42d;

        readonly FontResolver fonts = FontResolver.Default;
        readonly Dictionary<FontData,Glyphs> faces = [];
        readonly Dictionary<(string,bool,bool),ResolvedFont> chosen = [];
        readonly Dictionary<(string,bool,bool),ResolvedFont?> others = [];

        // 9.9. The glyphs of a font that are used, under their own numbers.
        /// <param name="known">Those the document has already.</param>
        sealed class Glyphs(FontData font,Reference id,Dict definition,SortedDictionary<uint,string>? known = null)
        {
            internal readonly FontData Font = font;
            internal readonly Reference Id = id;
            internal readonly Dict Definition = definition;
            internal readonly SortedDictionary<uint,string> Used = known ?? [];
            /// <summary>Whether the document lacks some of it.</summary>
            internal bool Grown { get; private set; } = known == null;

            /// <summary>Whether the glyph can stand for this text everywhere.</summary>
            internal bool Use(uint glyph,string text)
            {
                if (Used.TryGetValue(glyph,out var before) && before.Length != 0) return before == text;
                (Used[glyph],Grown) = (text,true);
                return true;
            }

            internal double Width(uint glyph) => Typesetter.Width(Font,glyph);
        }

        internal static double Width(FontData font,uint glyph) => Math.Round(font.GlyphAdvance(glyph)*1000d/font.UnitsPerEm,2);

        ResolvedFont Main(PdfTextFormat format)
        {
            var key = (format.Font,format.Bold,format.Italic);
            if (chosen.TryGetValue(key,out var known)) return known;
            ResolvedFont? font = null;
            try { font = fonts.ResolveTypeface(format.Font,format.Bold,format.Italic); }
            catch (InvalidOperationException) { }
            return chosen[key] = font != null && Permitted(font.Data) ? font : Spare(format);
        }

        /// <summary>The font a format gets.</summary>
        internal FontData Face(PdfTextFormat format) => Main(format).Data;

        static bool Permitted(FontData font) => FontGrant.Read(font.Table("OS/2")) is not { Editable:false };

        // The font that this library brings for letters it writes itself.
        ResolvedFont Spare(PdfTextFormat format)
        {
            foreach (string family in new[] { "Arial","Liberation Sans","DejaVu Sans" })
                if (fonts.TryResolveFamily(family,format.Bold,format.Italic) is { } font && Permitted(font.Data)) return font;
            return new(Bundled.Value,format.Bold,format.Italic);
        }

        static readonly Lazy<FontData> Bundled = new(() =>
        {
            using var source = typeof(PdfDocument).Assembly.GetManifestResourceStream("PdfRoboto.ttf") ??
                throw new InvalidDataException("Missing PDF fallback font.");
            var data = new byte[checked((int)source.Length)];
            source.ReadExactly(data);
            return new(data,"Roboto-Regular.ttf","Roboto");
        });

        // Characters the font does not have come from another one that has them, whole clusters at a time.
        List<TextRun> Runs(string text,PdfTextFormat format,Func<ResolvedFont,TextStyle> style)
        {
            var main = Main(format);
            var result = new List<TextRun>();
            foreach (var (piece,slot,script) in Scripts.Split(text))
            {
                if (piece.Length == 0) continue;
                if (main.Data.Covers(piece))
                {
                    result.Add(new(piece,style(main)));
                    continue;
                }
                var current = main;
                int from = 0;
                for (int i = 0; i < piece.Length;)
                {
                    int length = StringInfo.GetNextTextElementLength(piece,i);
                    string cluster = piece.Substring(i,length);
                    var wanted = string.IsNullOrWhiteSpace(cluster) ? current : FontFor(cluster,slot,script,format,main,current);
                    if (wanted.Data != current.Data)
                    {
                        if (i > from) result.Add(new(piece[from..i],style(current)));
                        (current,from) = (wanted,i);
                    }
                    i += length;
                }
                result.Add(new(piece[from..],style(current)));
            }
            return result;
        }

        ResolvedFont FontFor(string cluster,FontSlot slot,string? script,PdfTextFormat format,ResolvedFont main,ResolvedFont current)
        {
            // What only joins or selects a form has no glyph of its own to look for.
            string visible = string.Concat(cluster.EnumerateRunes().Where(r => r.Value is not (0x200c or 0x200d or >= 0xfe00 and <= 0xfe0f)));
            if (main.Data.Covers(visible)) return main;
            if (current.Data != main.Data && current.Data.Covers(visible)) return current;
            var own = cluster.EnumerateRunes().Select(r => Scripts.Of(r.Value)).FirstOrDefault(s => s != null) ?? (FontSlot.Latin,null);
            IEnumerable<(FontSlot,string?)> places = own.Slot == FontSlot.EastAsian
                ? [own,(slot,script),(FontSlot.EastAsian,null),(FontSlot.EastAsian,"Hans"),(FontSlot.EastAsian,"Hant"),(FontSlot.EastAsian,"Hang")]
                : [own,(slot,script),(FontSlot.Latin,null),(FontSlot.EastAsian,null)];
            foreach (var (part,name) in places)
                foreach (string family in Scripts.Fallbacks(part,name))
                    if (Other(family,format) is { } other && other.Data.Covers(visible)) return other;
            return main;
        }

        ResolvedFont? Other(string family,PdfTextFormat format)
        {
            var key = (family,format.Bold,format.Italic);
            if (!others.TryGetValue(key,out var font))
                others[key] = font = fonts.TryResolveFamily(family,format.Bold,format.Italic) is { } found && Permitted(found.Data) ? found : null;
            return font;
        }

        /// <summary>Set a text into lines.</summary>
        /// <param name="width">How wide the lines can be. The alignment refers to it as well.</param>
        /// <param name="wrap">Whether a line that is longer is broken.</param>
        /// <param name="backwards">Whether it is read from right to left. Otherwise its first letters decide.</param>
        internal LaidOutText Layout(string text,PdfTextFormat format,double width,bool wrap,bool? backwards = null)
        {
            if (text.Length > 1_000_000) throw new InvalidDataException("PDF text length limit.");
            var color = new RgbColor((format.Color>>16 & 255)/255d,(format.Color>>8 & 255)/255d,(format.Color & 255)/255d);
            // One style for each font: runs of the same one are measured together.
            var styles = new Dictionary<FontData,TextStyle>();
            TextStyle Style(ResolvedFont font) => styles.TryGetValue(font.Data,out var known) ? known : styles[font.Data] =
                new(font,format.Size,color,format.Bold,format.Italic,LetterSpacing:format.LetterSpacing) { Natural = true,Unrounded = true };
            var ending = Style(Main(format));
            var paragraphs = text.ReplaceLineEndings("\n").Split('\n').Select(line => new ParagraphInput
            {
                Runs = Runs(line,format,Style), EndStyle = ending, MarkStyle = ending, Spacing = new(false,format.LineSpacing),
                Align = format.Alignment switch { PdfTextAlignment.Center => "ctr", PdfTextAlignment.Right => "r", PdfTextAlignment.Justify => "just", _ => "l" },
                RightToLeft = backwards ?? RightToLeft(line), DefaultTabSize = 36
            }).ToArray();
            return TextLayout.Layout(paragraphs,width,wrap);
        }

        // UAX #9, P2 and P3. The first letter with a direction decides.
        static bool RightToLeft(string text)
        {
            foreach (var c in text.EnumerateRunes())
            {
                if (c.Value is >= 0x590 and <= 0x8ff or >= 0xfb1d and <= 0xfdff or >= 0xfe70 and <= 0xfeff or >= 0x10800 and <= 0x10fff)
                    return Rune.IsLetter(c);
                if (Rune.IsLetter(c)) return false;
            }
            return false;
        }

        /// <summary>The size of the largest letters with which a text fits into a box.</summary>
        internal double Fitting(string text,PdfTextFormat format,double width,double height)
        {
            // A word is only divided where it would be too small to read otherwise.
            double widest = Words(text).Distinct().OrderByDescending(w => w.Length).Take(100).Select(w => Width(Layout(w,format with { Size = 100 },1e6,wrap:false))).DefaultIfEmpty().Max();
            double low = 1, high = Math.Min(Math.Min(height,144),widest > 0 ? Math.Max(5,(width+.01)/widest*100) : 144);
            for (int i = 0; i < 12; i++)
            {
                double middle = (low+high)/2;
                var layout = Layout(text,format with { Size = middle },width,wrap:true);
                if (layout.Height <= height && Width(layout) <= width+.01) low = middle;
                else high = middle;
            }
            return low;
        }

        // What stands between the places where a line can be broken.
        static IEnumerable<string> Words(string text)
        {
            var breaks = LineBreaker.Opportunities(text);
            for (int from = 0,to; from < text.Length; from = to)
            {
                for (to = from+1; to < text.Length && !breaks[to-1] && text[to-1] is not ('\n' or '\r');) to++;
                if (text[from..to].Trim() is { Length:>0 } word) yield return word;
            }
        }

        /// <summary>The width of the longest line.</summary>
        internal static double Width(LaidOutText text) => text.Lines.Count == 0 ? 0 : text.Lines.Max(l => l.Runs.Count == 0 ? 0 : l.Runs.Max(r => r.X+r.Width)-l.Runs.Min(r => r.X));

        /// <summary>Write the operators that show a text.</summary>
        /// <param name="place">Where a place of the text area (from its upper left corner, down) is in the space of the program.</param>
        /// <param name="name">The name by which the program refers to a font.</param>
        /// <param name="invisible">Whether the text is only there to be found and selected.</param>
        internal void Show(StringBuilder program,LaidOutText text,PdfTextFormat format,Matrix place,Func<Reference,string> name,bool invisible = false)
        {
            var lines = new StringBuilder();
            program.Append("q\nBT\n").Append(Color(format)).Append(" rg\n");
            if (invisible) program.Append("3 Tr\n");
            Write(program,text,format,place,name,invisible,lines);
            program.Append("ET\n").Append(lines).Append("Q\n");
        }

        static string Color(PdfTextFormat format) => PageOverlay.Numbers((format.Color>>16 & 255)/255d,(format.Color>>8 & 255)/255d,(format.Color & 255)/255d);

        /// <summary>Write the letters of a text into a text object. Its color and everything else that they do not need is what the
        /// program has chosen before.</summary>
        /// <param name="lines">Takes the lines below letters and through them, if they are wanted.</param>
        /// <returns>The mode the text object has now. If it is not zero, the width of lines and their color are other ones as well.</returns>
        internal int Write(StringBuilder program,LaidOutText text,PdfTextFormat format,Matrix place,Func<Reference,string> name,bool invisible,StringBuilder? lines)
        {
            string color = Color(format), font = "";
            int mode = 0;
            foreach (var line in text.Lines)
            {
                // In the order in which the text is read.
                var runs = line.Runs.OrderBy(r => r.Start).ToArray();
                for (int first = 0,next; first < runs.Length; first = next)
                {
                    var run = runs[first];
                    var resolved = run.Style.Font;
                    double size = run.Style.Size,baseline = line.Baseline-run.Lift;
                    for (next = first+1; next < runs.Length && runs[next].Style.Font == resolved && runs[next].Lift == run.Lift; next++) { }
                    var face = FaceOf(resolved.Data);
                    string selected = name(face.Id)+" "+PageOverlay.Number(size)+" Tf\n";
                    if (selected != font) program.Append(font = selected);
                    int wanted = resolved.SyntheticBold ? 2 : 0;
                    if (wanted != mode && !invisible)
                    {
                        if (wanted == 2) program.Append(color).Append(" RG ").Append(PageOverlay.Number(size*Embolden)).Append(" w ");
                        program.Append(wanted).Append(" Tr\n");
                        mode = wanted;
                    }
                    program.Append(PageOverlay.Numbers(place.Then(new(1,0,resolved.SyntheticItalic ? Slant : 0,-1,run.X,baseline)))).Append(" Tm\n");
                    var pen = new Pen(program,face,size);
                    foreach (var part in runs.AsSpan(first,next-first))
                    {
                        pen.Show(part.Text,resolved.Data.Glyphs(part.Text,part.Style.Kerning,part.RightToLeft),part.X-run.X,format.LetterSpacing);
                        if (invisible || lines == null || !format.Underline && !format.StrikeOut) continue;
                        lines.Append("q ").Append(PageOverlay.Numbers(place)).Append(" cm ").Append(color).Append(" rg\n");
                        if (format.Underline) Line(resolved.Data.UnderlinePosition,resolved.Data.UnderlineThickness);
                        if (format.StrikeOut) Line(-resolved.Data.StrikeoutPosition,resolved.Data.StrikeoutThickness);
                        lines.Append("Q\n");

                        void Line(double below,double thick)
                        {
                            thick = Math.Max(thick,.02)*size;
                            lines.Append(PageOverlay.Numbers(part.X,baseline+below*size-thick/2,part.Width,thick)).Append(" re f\n");
                        }
                    }
                    pen.End();
                }
            }
            return mode;
        }

        // 9.4.3. The glyphs of one line, each moved to the place it has there.
        sealed class Pen(StringBuilder program,Glyphs face,double size)
        {
            double at, rise;
            bool open;

            void Close()
            {
                if (open) program.Append("] TJ\n");
                open = false;
            }

            internal void End()
            {
                Close();
                if (rise != 0) program.Append("0 Ts\n");
            }

            internal void Show(string text,ShapedGlyph[] glyphs,double x,double spacing)
            {
                if (glyphs.Length == 0) return;
                // What each of the glyphs stands for. Several of them can share some characters.
                var starts = glyphs.Select(g => g.Cluster).Distinct().Order().ToArray();
                string Meaning(int cluster)
                {
                    int i = Array.BinarySearch(starts,cluster);
                    return text[cluster..(i+1 < starts.Length ? starts[i+1] : text.Length)];
                }
                var places = new double[glyphs.Length];
                bool plain = true;
                var seen = new HashSet<int>();
                for (int i = 0; i < glyphs.Length; i++)
                {
                    var g = glyphs[i];
                    places[i] = x+g.OffsetX*size;
                    bool last = i+1 == glyphs.Length || glyphs[i+1].Cluster != g.Cluster;
                    x += (g.Advance+g.Kerning)*size+(last && spacing != 0 ? spacing*Meaning(g.Cluster).EnumerateRunes().Count() : 0);
                    // An accent of its own has no width, and what is not the first glyph of its characters says nothing.
                    plain &= face.Use(g.Id,seen.Add(g.Cluster) ? Meaning(g.Cluster) : "\u200b") && seen.Count == i+1;
                }
                if (!plain)
                {
                    Close();
                    program.Append("/Span <</ActualText ").Append(Hex(text)).Append(">> BDC\n");
                }
                // In the order in which the characters are read, also from right to left.
                foreach (int i in Enumerable.Range(0,glyphs.Length).OrderBy(i => glyphs[i].Cluster))
                {
                    double up = Math.Round(glyphs[i].OffsetY*size,4);
                    if (up != rise)
                    {
                        Close();
                        program.Append(PageOverlay.Number(rise = up)).Append(" Ts\n");
                    }
                    if (!open) program.Append('[');
                    open = true;
                    double back = (at-places[i])*1000/size;
                    if (Math.Abs(back) >= .1)
                    {
                        back = Math.Round(back,1);
                        program.Append(PageOverlay.Number(back));
                        at -= back*size/1000;
                    }
                    program.Append('<').Append(glyphs[i].Id.ToString("X4",CultureInfo.InvariantCulture)).Append('>');
                    at += face.Width(glyphs[i].Id)*size/1000;
                }
                if (plain) return;
                Close();
                program.Append("EMC\n");
            }
        }

        static string Hex(string text) => "<FEFF"+Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(text))+">";

        Glyphs FaceOf(FontData font)
        {
            if (faces.TryGetValue(font,out var face)) return face;
            if (written?.Find(objects,font) is var (id,known)) return faces[font] = new(font,id,new(),known);
            var definition = new Dict();
            return faces[font] = new(font,objects.Add(definition),definition);
        }

        /// <summary>Write the fonts, each with the glyphs that have been used.</summary>
        internal void Finish()
        {
            foreach (var face in faces.Values)
                if (face.Grown && face.Definition.Count == 0) Embed(face);
        }

        void Embed(Glyphs face)
        {
            var font = face.Font;
            byte[] whole = font.Memory?.ToArray() ?? File.ReadAllBytes(font.Path);
            var axes = font.Variations ?? (font.Weight > 0 ? [("wght",font.Weight)] : null);
            // A font that must not be cut down comes along as it is.
            bool complete = FontGrant.Read(font.Table("OS/2")) is { NoSubset:true } && axes == null && whole is not [0x74,0x74,0x63,0x66,..];
            byte[] program = complete ? whole : FontSubset.Subset(whole,font.Index,face.Used.Keys,[],axes,font.WeightAxis != null || axes != null) ??
                throw new NotSupportedException("The font "+font.Family+" cannot be embedded.");
            var tables = Tables(program);
            bool outlines = tables.ContainsKey("glyf");
            // Letters with an accent are made of others, which have a width as well.
            if (outlines)
                foreach (uint glyph in Outlines(program,tables)) face.Used.TryAdd(glyph,"");
            string name = Name(font,complete ? null : face.Used.Keys);
            double Units(double em) => Math.Round(em*1000);
            var (ascender,descender,_) = font.Hhea;
            int style = (font.Serif ? 2 : 0)|(font.FixedPitch ? 1 : 0)|32;
            double angle = Table("post") is { Length:>=8 } post ? BinaryPrimitives.ReadInt32BigEndian(post.AsSpan(4))/65536d : 0;
            if (angle != 0) style |= 64;
            var box = Table("head") is { Length:>=44 } head ? Enumerable.Range(0,4).Select(i =>
                Units(BinaryPrimitives.ReadInt16BigEndian(head.AsSpan(36+2*i))/(double)font.UnitsPerEm)).ToArray() : [0,Units(-descender),1000,Units(ascender)];
            var descriptor = new Dict
            {
                ["Type"] = "FontDescriptor", ["FontName"] = name, ["Flags"] = style, ["FontBBox"] = box.Cast<object>().ToArray(),
                ["ItalicAngle"] = Math.Round(angle,2), ["Ascent"] = Units(ascender), ["Descent"] = Units(-descender),
                ["CapHeight"] = Units(font.CapHeight), ["StemV"] = Math.Round(50+Math.Pow(font.WeightClass/65d,2))
            };
            if (outlines)
            {
                byte[] part = Sfnt(program,tables,["cvt ","fpgm","glyf","head","hhea","hmtx","loca","maxp","prep"]);
                descriptor["FontFile2"] = objects.Add(PageOverlay.Stream(part,new() { ["Length1"] = part.Length }));
            }
            else if (tables.TryGetValue("CFF ",out var cff))
                descriptor["FontFile3"] = objects.Add(PageOverlay.Stream(program[cff.At..(cff.At+cff.Length)],new() { ["Subtype"] = "CIDFontType0C" }));
            else throw new NotSupportedException("The font "+font.Family+" cannot be embedded.");
            var child = new Dict
            {
                ["Type"] = "Font", ["Subtype"] = outlines ? "CIDFontType2" : "CIDFontType0", ["BaseFont"] = name,
                ["CIDSystemInfo"] = new Dict { ["Registry"] = "Adobe"u8.ToArray(),["Ordering"] = "Identity"u8.ToArray(),["Supplement"] = 0 },
                ["FontDescriptor"] = objects.Add(descriptor), ["W"] = Widths(face)
            };
            if (outlines) child["CIDToGIDMap"] = "Identity";
            var d = face.Definition;
            d["Type"] = "Font";
            d["Subtype"] = "Type0";
            // 9.7.6.1. A CFF font without character identifiers of its own takes the name of its map as well.
            d["BaseFont"] = outlines ? name : name+"-Identity-H";
            d["Encoding"] = "Identity-H";
            d["DescendantFonts"] = new object[] { objects.Add(child) };
            d["ToUnicode"] = objects.Add(PageOverlay.Stream(Encoding.ASCII.GetBytes(Meanings(face.Used.Where(g => g.Value.Length != 0).Select(g => (g.Key,g.Value))))));
            objects.Become(face.Id,d);
            written?.Add(font,face.Id);

            byte[]? Table(string tag) => tables.TryGetValue(tag,out var t) ? program[t.At..(t.At+t.Length)] : font.Table(tag);
        }

        // The glyphs that a TrueType font draws something for.
        static IEnumerable<uint> Outlines(byte[] font,Dictionary<string,(int At,int Length)> tables)
        {
            if (!tables.TryGetValue("loca",out var places) || !tables.TryGetValue("head",out var head) || head.Length < 52) yield break;
            bool large = BinaryPrimitives.ReadInt16BigEndian(font.AsSpan(head.At+50)) != 0;
            int size = large ? 4 : 2;
            long Place(int i) => large ? BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(places.At+4*i)) : BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(places.At+2*i));
            for (int i = 0; i+1 < places.Length/size; i++)
                if (Place(i+1) > Place(i)) yield return (uint)i;
        }

        // 9.7.4.3. Neighbouring glyphs share a list.
        static object[] Widths(Glyphs face)
        {
            var result = new List<object>();
            List<object>? list = null;
            uint before = 0;
            foreach (uint glyph in face.Used.Keys)
            {
                if (list == null || glyph != before+1)
                {
                    if (list != null) result.Add(list.ToArray());
                    result.Add((int)glyph);
                    list = [];
                }
                list.Add(face.Width(glyph));
                before = glyph;
            }
            if (list != null) result.Add(list.ToArray());
            return result.ToArray();
        }

        /// <summary>9.10.3. A map that tells which text the codes of a font stand for.</summary>
        internal static string Meanings(IEnumerable<(uint Code,string Text)> letters)
        {
            var map = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n"+
                "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n"+
                "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n");
            foreach (var part in letters.Chunk(100))
            {
                map.Append(part.Length).Append(" beginbfchar\n");
                foreach (var (glyph,text) in part)
                    map.Append('<').Append(glyph.ToString("X4",CultureInfo.InvariantCulture)).Append("> <")
                        .Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(text))).Append(">\n");
                map.Append("endbfchar\n");
            }
            return map.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n").ToString();
        }

        /// <summary>The name of a font with these of its glyphs, or with all of them.</summary>
        internal static string Name(FontData font,IEnumerable<uint>? glyphs) => (glyphs == null ? "" : Tag(font,glyphs)+"+")+PostScriptName(font);

        // 9.9.2. Six letters that tell the subsets of a font apart, also those of its instances.
        static string Tag(FontData font,IEnumerable<uint> glyphs)
        {
            ulong hash = 14695981039346656037;
            foreach (uint part in glyphs.Concat(font.Instance.Select(c => (uint)c))) hash = (hash^part)*1099511628211;
            return string.Create(6,hash,(tag,h) => { for (int i = 0; i < 6; i++) { tag[i] = (char)('A'+h%26); h /= 26; } });
        }

        static string PostScriptName(FontData font)
        {
            if (font.Table("name") is { Length:>=6 } names)
            {
                int count = BinaryPrimitives.ReadUInt16BigEndian(names.AsSpan(2)), strings = BinaryPrimitives.ReadUInt16BigEndian(names.AsSpan(4));
                for (int i = 0; i < count && 6+12*(i+1) <= names.Length; i++)
                {
                    var row = names.AsSpan(6+12*i,12);
                    int length = BinaryPrimitives.ReadUInt16BigEndian(row[8..]), at = strings+BinaryPrimitives.ReadUInt16BigEndian(row[10..]);
                    if (BinaryPrimitives.ReadUInt16BigEndian(row) != 3 || BinaryPrimitives.ReadUInt16BigEndian(row[6..]) != 6 || at+length > names.Length) continue;
                    string name = Encoding.BigEndianUnicode.GetString(names,at,length);
                    if (name.Length is > 0 and < 64 && name.All(c => c is > ' ' and <= '~' && !"[](){}<>/%#".Contains(c))) return name;
                }
            }
            string family = new(font.Family.Where(char.IsAsciiLetterOrDigit).ToArray());
            return family.Length == 0 ? "Font" : family;
        }

        static Dictionary<string,(int At,int Length)> Tables(byte[] font)
        {
            var tables = new Dictionary<string,(int,int)>();
            for (int i = 0; i < BinaryPrimitives.ReadUInt16BigEndian(font.AsSpan(4)); i++)
            {
                var row = font.AsSpan(12+16*i,16);
                tables[Encoding.Latin1.GetString(row[..4])] = ((int)BinaryPrimitives.ReadUInt32BigEndian(row[8..]),(int)BinaryPrimitives.ReadUInt32BigEndian(row[12..]));
            }
            return tables;
        }

        // 9.9.1, Table 124. Only the tables a reader draws the glyphs with.
        static byte[] Sfnt(byte[] font,Dictionary<string,(int At,int Length)> tables,string[] wanted)
        {
            var kept = wanted.Where(tables.ContainsKey).ToArray();
            int at = 12+16*kept.Length;
            var result = new byte[at+kept.Sum(t => (tables[t].Length+3)&~3)];
            int power = 1, log = 0;
            while (power*2 <= kept.Length) (power,log) = (power*2,log+1);
            BinaryPrimitives.WriteUInt32BigEndian(result,0x10000);
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(4),(ushort)kept.Length);
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(6),(ushort)(power*16));
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(8),(ushort)log);
            BinaryPrimitives.WriteUInt16BigEndian(result.AsSpan(10),(ushort)((kept.Length-power)*16));
            int head = -1;
            for (int i = 0; i < kept.Length; i++)
            {
                var (from,length) = tables[kept[i]];
                font.AsSpan(from,length).CopyTo(result.AsSpan(at));
                if (kept[i] == "head")
                {
                    head = at;
                    result.AsSpan(at+8,4).Clear();
                }
                var row = result.AsSpan(12+16*i,16);
                Encoding.Latin1.GetBytes(kept[i],row);
                BinaryPrimitives.WriteUInt32BigEndian(row[4..],Sum(result.AsSpan(at,(length+3)&~3)));
                BinaryPrimitives.WriteUInt32BigEndian(row[8..],(uint)at);
                BinaryPrimitives.WriteUInt32BigEndian(row[12..],(uint)length);
                at += (length+3)&~3;
            }
            if (head >= 0) BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(head+8),0xb1b0afba-Sum(result));
            return result;

            static uint Sum(ReadOnlySpan<byte> data)
            {
                uint sum = 0;
                for (int i = 0; i+3 < data.Length; i += 4) sum += BinaryPrimitives.ReadUInt32BigEndian(data[i..]);
                return sum;
            }
        }
    }
}
