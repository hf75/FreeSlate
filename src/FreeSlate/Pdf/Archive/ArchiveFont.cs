using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Text;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>One font of a document for archives.</summary>
    sealed class ArchiveFont(PdfDocument document,PdfFile.PlannedObjects objects,FontUse use,ArchiveNotes notes) : IDisposable
    {
        /// <param name="Cid">Its number in a composite font.</param>
        /// <param name="Face">Where its outline comes from.</param>
        sealed record Sign(uint Code,int Length,PdfFont.Letter Letter,int Cid,FontData? Face)
        {
            internal byte[] Bytes => Enumerable.Range(0,Length).Select(i => (byte)(Code>>8*(Length-1-i))).ToArray();
        }

        readonly PdfFile file = document.file;
        readonly Reference id = document.file.ReferenceTo(use.Font);
        PdfFont font = null!;
        PdfFont? other;
        List<Sign> signs = null!;

        string Name => font.Name.Length == 0 ? "without a name" : font.Name;
        Dict Font => objects.Dictionary(id)!;
        // The part that the widths and the program belong to.
        Reference Metrics => font.IsComposite && objects.Array(Font.Get("DescendantFonts")).FirstOrDefault() is Reference r ? objects.Final(r) : id;

        public void Dispose() => other?.Dispose();

        internal PdfArchiveLevel Run()
        {
            font = document.fonts[use.Font];
            if (font.IsComposite && objects.Array(Font.Get("DescendantFonts")).FirstOrDefault() is Dict { Stream:null } direct) objects.Set(id,"DescendantFonts",new object?[] { objects.Add(ObjectPlan.Copy(direct)) });
            signs = Signs(font);
            if (objects.Name(Font.Get("Type")) != "Font") objects.Set(id,"Type","Font");
            if (font.Type3 != null) Drawn();
            else if (use.Seen)
            {
                if (!font.Embedded) Embed();
                else if (!Fits()) Repair();
                Describe();
            }
            return Meanings();
        }

        List<Sign> Signs(PdfFont font)
        {
            var result = new List<Sign>(use.Codes.Count);
            foreach (var (code,length) in use.Codes.OrderBy(c => c.Length).ThenBy(c => c.Code))
            {
                var sign = new Sign(code,length,default,0,null);
                int at = 0;
                var letter = font.Next(sign.Bytes,ref at);
                result.Add(sign with { Letter = letter,Cid = font.Drawn.Cid,Face = font.Drawn.Face });
            }
            return result;
        }

        // OpenType 1.9, OS/2: fsType. A font that must not come along, or that says nothing about it.
        static bool Free(FontData face) => FontGrant.Read(face.Table("OS/2")) is { Usage:not 2,BitmapOnly:false };

        void Embed()
        {
            var from = signs.Where(s => s.Letter.Path.Length != 0 && s.Face != null).Select(s => s.Face!).Distinct().ToArray();
            string why = "";
            if (from.Any(f => !Free(f)))
            {
                // One with the same widths can take its place.
                why = " "+string.Join(" and ",from.Where(f => !Free(f)).Select(f => f.Family).Distinct())+" must not be part of a document.";
                var supplied = file.SuppliedFonts;
                file.SuppliedFonts = PdfFont.Bundled;
                try { other = new(file,use.Font); }
                finally { file.SuppliedFonts = supplied; }
                signs = Signs(other);
                from = signs.Where(s => s.Letter.Path.Length != 0 && s.Face != null).Select(s => s.Face!).Distinct().ToArray();
            }
            bool lost = signs.Any(s => s.Letter.Path.Length == 0 && s.Letter.Id == 0 && s.Letter.Text is { Length:>0 } text && !string.IsNullOrWhiteSpace(text) && text[0] >= ' ');
            if (from.Any(f => !Free(f)) || lost && from.Length == 0)
            {
                notes.Problem(PdfArchiveTopic.Font,use.Page,$"The font {Name} is missing, and there is none that could take its place.{why}");
                return;
            }
            if (lost) notes.Changed(PdfArchiveTopic.Font,use.Page,$"Some letters of the missing font {Name} are in no other font.");
            Renew();
            var names = from.Select(f => f.Family).Distinct().ToArray();
            notes.Changed(PdfArchiveTopic.Font,use.Page,font.HasProgram ? $"The font {Name} is damaged. Its letters come from {string.Join(", ",names)} now."
                : names.Length == 0 || names is [var only] && only.Replace(" ","") == Name.Split('-',',')[0] ? $"The font {Name} is part of the document now.{why}"
                : $"The font {Name} is missing in the document. Its letters come from {string.Join(", ",names)}, which is part of it now.{why}");
        }

        const double Close = 1;

        bool Wrong(Sign s) => font.ProgramWidth(s.Letter.Id) is double width && Math.Abs(width-s.Letter.Width*1000) > Close;

        // 6.2.11.2 to 6.2.11.8 of ISO 19005-2.
        bool Fits()
        {
            if (signs.Any(s => s.Letter.Id == 0 || Wrong(s))) return false;
            if (!font.IsTrueType || font.IsComposite) return true;
            int flags = (int)(objects.Number(objects.Dictionary(Font.Get("FontDescriptor"))?.Get("Flags")) ?? 0);
            var tables = font.Tables().Distinct().ToArray();
            var encoding = objects.Resolve(Font.Get("Encoding"));
            if (objects.Name(Font.Get("Subtype")) != "TrueType") return false;
            if ((flags & 4) != 0) return encoding == null && (tables.Length == 1 || tables.Contains((3,0)));
            if (encoding is string name) return name is "WinAnsiEncoding" or "MacRomanEncoding" && tables.Length != 0;
            return encoding is Dict { Stream:null } own && objects.Name(own.Get("BaseEncoding")) is "WinAnsiEncoding" or "MacRomanEncoding" && (objects.Array(own.Get("Differences")) is var others &&
                others.All(o => objects.Resolve(o) is not string difference || PdfFontTables.Unicode(difference).Length != 0) && (others.Length == 0 || tables.Contains((3,1))));
        }

        // The same program with what is wrong about it put right. Others than TrueType ones are made anew.
        void Repair()
        {
            var descriptor = objects.Dictionary(objects.Dictionary(Metrics)!.Get("FontDescriptor"));
            byte[]? program = null;
            if (font.IsTrueType && objects.Dictionary(descriptor?.Get("FontFile2") ?? descriptor?.Get("FontFile3")) is { Stream:not null } stream)
                program = Changed(file.Decode(stream));
            bool widths = signs.Any(Wrong);
            if (program == null) Renew();
            else
            {
                var own = Descriptor();
                var written = PageOverlay.Stream(program);
                written["Length1"] = program.Length;
                objects.Set(own,"FontFile2",objects.Add(written));
                foreach (string key in new[] { "FontFile","FontFile3" })
                    if (objects.Dictionary(own)!.ContainsKey(key)) objects.Set(own,key,null);
            }
            if (widths) notes.Changed(PdfArchiveTopic.Font,use.Page,$"The font {Name} says the same widths for its letters now as the document.");
        }

        // A descriptor that no other font shares.
        Reference Descriptor()
        {
            var r = Metrics;
            var own = objects.Add(ObjectPlan.Copy(objects.Dictionary(objects.Dictionary(r)!.Get("FontDescriptor")),"CIDSet","CharSet"));
            objects.Set(r,"FontDescriptor",own);
            return own;
        }

        byte[]? Changed(byte[] data)
        {
            var advances = new Dictionary<int,double>();
            var more = new List<(int Glyph,double Advance)>();
            var glyphs = new Dictionary<Sign,int>();
            foreach (var s in signs)
            {
                double width = s.Letter.Width*1000;
                int glyph = (int)s.Letter.Id;
                // 6.2.11.8. Nothing stands for a letter that is missing, and a letter with two widths is two letters.
                if (glyph == 0 || Wrong(s) && advances.TryGetValue(glyph,out double known) && Math.Abs(known-width) > Close || !Wrong(s) && advances.ContainsKey(glyph))
                {
                    int same = more.FindIndex(m => m.Glyph == glyph && Math.Abs(m.Advance-width) < .01);
                    if (same < 0)
                    {
                        same = more.Count;
                        more.Add((glyph,width));
                    }
                    glyphs[s] = font.GlyphCount+same;
                    continue;
                }
                if (Wrong(s)) advances[glyph] = width;
                glyphs[s] = glyph;
            }
            // A glyph with a new width can have been met before with its own one.
            foreach (var s in signs)
                if (!Wrong(s) && glyphs[s] == (int)s.Letter.Id && advances.ContainsKey((int)s.Letter.Id))
                {
                    double width = s.Letter.Width*1000;
                    more.Add(((int)s.Letter.Id,width));
                    glyphs[s] = font.GlyphCount+more.Count-1;
                }
            if (font.GlyphCount+more.Count > 65535) return null;
            byte[]? maps = null;
            if (!font.IsComposite)
            {
                var codes = new Dictionary<int,int>();
                for (int code = 0; code < 256; code++)
                {
                    int at = 0;
                    if (font.Next([(byte)code],ref at).Id is not 0 and var glyph) codes[0xf000+code] = (int)glyph;
                }
                foreach (var (s,glyph) in glyphs) codes[0xf000+(int)s.Code] = glyph;
                maps = OutlineFont.Maps((3,0,codes));
            }
            var result = OutlineFont.Changed(data,advances.Count == 0 && more.Count == 0 ? null : advances,maps,more);
            if (result == null) return null;
            if (font.IsComposite)
            {
                if (more.Count != 0)
                {
                    var map = font.GlyphMap is { } old ? old[..(old.Length/2*2)] : Identity(font.GlyphCount);
                    Map(ref map,glyphs.Where(g => g.Value != (int)g.Key.Letter.Id).Select(g => (g.Key.Cid,g.Value)));
                    objects.Set(Metrics,"CIDToGIDMap",objects.Add(PageOverlay.Stream(map)));
                }
                return result;
            }
            Symbolic(Descriptor());
            if (objects.Name(Font.Get("Subtype")) != "TrueType") objects.Set(id,"Subtype","TrueType");
            Widths();
            return result;
        }

        static byte[] Identity(int count)
        {
            var map = new byte[2*count];
            for (int i = 0; i < count; i++) (map[2*i],map[2*i+1]) = ((byte)(i>>8),(byte)i);
            return map;
        }

        static void Map(ref byte[] map,IEnumerable<(int Cid,int Glyph)> glyphs)
        {
            var all = glyphs.ToArray();
            if (all.Length != 0 && 2*all.Max(g => g.Cid)+2 is var size && size > map.Length) Array.Resize(ref map,size);
            foreach (var (cid,glyph) in all) (map[2*cid],map[2*cid+1]) = ((byte)(glyph>>8),(byte)glyph);
        }

        // 9.6.6.4. The codes lead straight to the glyphs, and no names are needed.
        void Symbolic(Reference descriptor)
        {
            objects.Set(descriptor,"Flags",(double)((int)(objects.Number(objects.Dictionary(descriptor)!.Get("Flags")) ?? 0) & ~32 | 4));
            if (Font.ContainsKey("Encoding")) objects.Set(id,"Encoding",null);
            encoded = false;
        }

        // Whether names still say what the codes stand for.
        bool encoded = true;

        /// <summary>A new TrueType font of the outlines that stand for the letters now.</summary>
        void Renew()
        {
            var outlines = new OutlineFont();
            outlines.Add("",Matrix.Identity,0);
            var known = new Dictionary<(string,double,Matrix),int>();
            var glyphs = new List<(Sign Sign,int Glyph)>();
            // The letters of a narrow font come from a wide one. All are as much narrower as the widths of the document ask for on the whole.
            var narrower = font.Embedded ? [] : signs.Where(s => s.Letter.Path.Length != 0 && s.Letter.InkFit == null && s.Letter.Width > 0 && s.Face != null)
                .Select(s => s.Letter.Width*s.Face!.UnitsPerEm/Math.Max(1,(int)s.Face.GlyphAdvance(s.Letter.Id))).Order().ToArray();
            double factor = narrower.Length != 0 && narrower[narrower.Length/2] is > .4 and < .97 and var ratio ? ratio : 1;
            foreach (var s in signs)
            {
                var place = s.Letter.Path.Length == 0 ? Matrix.Identity : s.Letter.InkTransform(OutlineFont.Units);
                if (factor != 1 && s.Letter.InkFit == null) place = place.Then(new(factor,0,0,1,0,0));
                if (!known.TryGetValue((s.Letter.Path,s.Letter.Width,place),out int glyph)) known[(s.Letter.Path,s.Letter.Width,place)] = glyph = outlines.Add(s.Letter.Path,place,s.Letter.Width);
                glyphs.Add((s,glyph));
            }
            var before = objects.Dictionary(objects.Dictionary(Metrics)!.Get("FontDescriptor"));
            double ascent = objects.Number(before?.Get("Ascent")) is > 0 and < 3000 and var up ? up : font.Reach.Above*1000, descent = -Math.Abs(objects.Number(before?.Get("Descent")) is not 0 and > -2000 and < 2000 and var down ? down : font.Reach.Below*1000);
            byte[] data = font.IsComposite ? outlines.Write(ascent/1000,descent/1000) : outlines.Write(ascent/1000,descent/1000,(3,0,glyphs.ToDictionary(g => 0xf000+(int)g.Sign.Code,g => g.Glyph)));
            var program = PageOverlay.Stream(data);
            program["Length1"] = data.Length;
            var descriptor = Descriptor();
            string plain = objects.Name(Font.Get("BaseFont")) is { Length:>0 } called ? called.Length > 7 && called[6] == '+' ? called[7..] : called : "Font";
            ulong hash = 14695981039346656037;
            foreach (byte b in data) hash = (hash^b)*1099511628211;
            string name = string.Create(6,hash,(tag,h) => { for (int i = 0; i < 6; i++) { tag[i] = (char)('A'+h%26); h /= 26; } })+"+"+plain;
            var traits = font.Characteristics;
            int flags = (int)(objects.Number(before?.Get("Flags")) ?? (traits.Proportional ? 0 : 1)+(traits.Serifed ? 2 : 0)+(traits.Italic ? 64 : 0));
            foreach (var (key,value) in new (string,object?)[] { ("Type","FontDescriptor"),("FontName",name),("Flags",(double)(flags & ~32 | 4)),("FontFile2",objects.Add(program)),("FontFile",null),("FontFile3",null),
                ("FontBBox",outlines.Box.Select(v => (object?)v).ToArray()),("Ascent",ascent),("Descent",descent),("CapHeight",before?.Get("CapHeight") ?? ascent),("ItalicAngle",before?.Get("ItalicAngle") ?? (traits.Italic ? -12 : 0)),
                ("StemV",before?.Get("StemV") ?? (traits.FontWeight >= 600 ? 120 : 80)) })
                if (value != null || objects.Dictionary(descriptor)!.ContainsKey(key)) objects.Set(descriptor,key,value);
            objects.Set(Metrics,"BaseFont",name);
            objects.Set(id,"BaseFont",name);
            if (font.IsComposite)
            {
                objects.Set(Metrics,"Subtype","CIDFontType2");
                var map = Array.Empty<byte>();
                Map(ref map,glyphs.Select(g => (g.Sign.Cid,g.Glyph)));
                objects.Set(Metrics,"CIDToGIDMap",objects.Add(PageOverlay.Stream(map)));
                if (objects.Dictionary(objects.Dictionary(Metrics)!.Get("CIDSystemInfo")) == null)
                    objects.Set(Metrics,"CIDSystemInfo",new Dict { ["Registry"] = "Adobe"u8.ToArray(),["Ordering"] = "Identity"u8.ToArray(),["Supplement"] = 0 });
                return;
            }
            objects.Set(id,"Subtype","TrueType");
            Symbolic(descriptor);
            Widths();
        }

        // Table 111. Only the fonts that every reader has could leave out their widths.
        void Widths()
        {
            int first = (int)signs.Min(s => s.Code), last = (int)signs.Max(s => s.Code);
            if (objects.Natural(Font.Get("FirstChar")) is int from && objects.Natural(Font.Get("LastChar")) is int to && objects.Array(Font.Get("Widths")).Length == to-from+1 && from <= first && to >= last) return;
            var widths = new object?[last-first+1];
            Array.Fill(widths,0);
            foreach (var s in signs) widths[s.Code-first] = Math.Round(s.Letter.Width*1000,3);
            foreach (var (key,value) in new (string,object)[] { ("FirstChar",first),("LastChar",last),("Widths",widths) }) objects.Set(id,key,value);
        }

        // 6.2.11.2 to 6.2.11.4. What the dictionaries say about the program.
        void Describe()
        {
            if (!font.IsComposite) Widths();
            var metrics = objects.Dictionary(Metrics)!;
            if (objects.Dictionary(metrics.Get("FontDescriptor")) is not { } descriptor) return;
            // A list of the letters has to be complete, and none is needed.
            if (descriptor.ContainsKey("CIDSet") || descriptor.ContainsKey("CharSet")) Descriptor();
            descriptor = objects.Dictionary(objects.Dictionary(Metrics)!.Get("FontDescriptor"))!;
            if (descriptor.Get("FontFile3") is Reference bare && objects.Dictionary(bare) is { Stream:not null } program)
            {
                var start = file.Decode(program).AsSpan();
                string wanted = start.Length > 0 && start[0] == 1 ? font.IsComposite ? "CIDFontType0C" : "Type1C" : "OpenType";
                if (objects.Name(program.Get("Subtype")) != wanted) objects.Set(bare,"Subtype",wanted);
            }
            if (!font.IsComposite)
            {
                if (font.Embedded && !font.IsTrueType && descriptor.ContainsKey("FontFile2") == false && objects.Name(Font.Get("Subtype")) is not ("Type1" or "MMType1")) objects.Set(id,"Subtype","Type1");
                return;
            }
            if (objects.Name(objects.Dictionary(Metrics)!.Get("Subtype")) == "CIDFontType2" && !objects.Dictionary(Metrics)!.ContainsKey("CIDToGIDMap")) objects.Set(Metrics,"CIDToGIDMap","Identity");
            // 6.2.11.3.1. The map from the codes and the font speak of the same characters.
            var encoding = objects.Resolve(Font.Get("Encoding"));
            var system = encoding is Dict { Stream:not null } map ? objects.Dictionary(map.Get("CIDSystemInfo")) : font.Collection is { } ordering
                ? new Dict { ["Registry"] = "Adobe"u8.ToArray(),["Ordering"] = Encoding.ASCII.GetBytes(ordering),["Supplement"] = objects.Dictionary(objects.Dictionary(Metrics)!.Get("CIDSystemInfo"))?.Get("Supplement") ?? 0 } : null;
            if (encoding is string name && name is not ("Identity-H" or "Identity-V") && font.Collection == null) notes.Problem(PdfArchiveTopic.Font,use.Page,$"The font {Name} counts its letters in a way that nobody knows: {name}.");
            if (system != null && objects.Dictionary(objects.Dictionary(Metrics)!.Get("CIDSystemInfo")) is var now && (now == null || new[] { "Registry","Ordering" }.Any(k => !objects.Alike(now.Get(k),objects,system.Get(k)))))
                objects.Set(Metrics,"CIDSystemInfo",ObjectPlan.Copy(system));
        }

        // 9.6.5. Letters that are programs. One that is missing draws nothing.
        void Drawn()
        {
            var missing = signs.Where(s => s.Letter.Procedure == null || objects.Dictionary(objects.Dictionary(Font.Get("CharProcs"))?.Get(s.Letter.Procedure)) is not { Stream:not null }).ToArray();
            if (missing.Length == 0 || objects.Dictionary(Font.Get("CharProcs")) is not { Stream:null } || objects.Dictionary(Font.Get("Encoding")) is not { Stream:null } encoding) return;
            var procedures = objects.Own(id,"CharProcs")!.Value;
            var widths = objects.Array(Font.Get("Widths"));
            int first = objects.Natural(Font.Get("FirstChar")) ?? 0;
            var differences = objects.Array(encoding.Get("Differences")).ToList();
            foreach (var s in missing)
            {
                string name = s.Letter.Procedure is { Length:>0 } told ? told : "blank"+s.Code.ToString(CultureInfo.InvariantCulture);
                double width = objects.Number(widths.ElementAtOrDefault((int)s.Code-first)) ?? 0;
                objects.Set(procedures,name,objects.Add(PageOverlay.Stream(Encoding.ASCII.GetBytes(PageOverlay.Number(width)+" 0 d0\n"))));
                if (s.Letter.Procedure is not { Length:>0 }) differences.AddRange([(double)s.Code,name]);
            }
            var own = objects.Own(id,"Encoding")!.Value;
            objects.Set(own,"Differences",differences.ToArray());
        }

        static bool Good(string text)
        {
            if (text.Length == 0) return false;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] is '\0' or '\ufeff' or '\ufffe') return false;
                if (char.IsHighSurrogate(text[i]) && i+1 < text.Length && char.IsLowSurrogate(text[i+1])) i++;
                else if (char.IsSurrogate(text[i])) return false;
            }
            return true;
        }

        // 6.2.11.7. What the letters mean.
        PdfArchiveLevel Meanings()
        {
            var meaning = signs.ToDictionary(s => (s.Length,Code:(int)s.Code),s => s.Letter.Text);
            bool all = meaning.Values.All(Good);
            var told = font.Said;
            bool complete = objects.Dictionary(Font.Get("ToUnicode")) is { Stream:not null } && meaning.Keys.All(k => told.TryGetValue(k,out var text) && Good(text)),
                named = Font.Get("ToUnicode") == null && encoded && Font.Get("Encoding") != null && signs.All(s => s.Letter.Source is PdfUnicodeSource.GlyphName or PdfUnicodeSource.CharacterCollection);
            if (!complete && !named && meaning.Values.Any(Good))
            {
                // What was said about other letters still holds.
                foreach (var (key,text) in told)
                    if (Good(text) && meaning.Count < 65536) meaning.TryAdd(key,text);
                objects.Set(id,"ToUnicode",objects.Add(PageOverlay.Stream(Written(meaning.Where(m => Good(m.Value))))));
            }
            else if (!complete && Font.ContainsKey("ToUnicode")) objects.Set(id,"ToUnicode",null);
            return !all ? PdfArchiveLevel.B : signs.Any(s => s.Letter.Text.EnumerateRunes().Any(r => r.Value is >= 0xe000 and <= 0xf8ff or >= 0xf0000)) ? PdfArchiveLevel.U : PdfArchiveLevel.A;
        }

        // 9.10.3.
        byte[] Written(IEnumerable<KeyValuePair<(int Length,int Code),string>> letters)
        {
            var map = new StringBuilder("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"+
                "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n");
            string Hex(int value,int length) => ((uint)value).ToString("X"+2*length,CultureInfo.InvariantCulture);
            IReadOnlyList<(int Size,int First,int Last)> spaces = font.IsComposite && font.CodeSpaces.Count is > 0 and <= 100 ? font.CodeSpaces : font.IsComposite ? [(2,0,65535)] : [(1,0,255)];
            map.Append(spaces.Count).Append(" begincodespacerange\n");
            foreach (var (size,first,last) in spaces) map.Append('<').Append(Hex(first,size)).Append("> <").Append(Hex(last,size)).Append(">\n");
            map.Append("endcodespacerange\n");
            foreach (var part in letters.Where(l => spaces.Any(s => s.Size == l.Key.Length)).OrderBy(l => l.Key.Length).ThenBy(l => (uint)l.Key.Code).Chunk(100))
            {
                map.Append(part.Length).Append(" beginbfchar\n");
                foreach (var ((length,code),text) in part) map.Append('<').Append(Hex(code,length)).Append("> <").Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(text))).Append(">\n");
                map.Append("endbfchar\n");
            }
            return Encoding.ASCII.GetBytes(map.Append("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n").ToString());
        }
    }
}
