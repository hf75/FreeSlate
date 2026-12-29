using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>9.9. The TrueType fonts in a document, with the letters that its pages show and without the others.</summary>
    sealed class FontShrinking(PdfDocument document,PdfFile.PlannedObjects objects,DrawnObjects drawn,CancellationToken token)
    {
        // What becomes of the program of a font, which several fonts can share.
        sealed class Use
        {
            internal readonly HashSet<int> Glyphs = [];
            internal readonly List<(Dict Font,Dict? Inner,Dict Descriptor)> Fonts = [];
            /// <summary>Something draws with it that is not looked into, so it keeps all letters.</summary>
            internal bool Whole;
            /// <summary>Somebody can write with it.</summary>
            internal bool Open;
        }

        readonly PdfFile file = document.file;
        readonly Dictionary<Dict,Use?> fonts = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<Dict,Use> programs = new(ReferenceEqualityComparer.Instance);
        readonly HashSet<(Dict Font,int Code)> known = [];
        readonly HashSet<(Dict Resources,bool Aside)> seen = [];
        readonly Stack<(Dict Resources,bool Aside)> pending = new();
        int remaining = 20_000_000;

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF resource limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        Use? Of(Dict font)
        {
            if (fonts.TryGetValue(font,out var found)) return found;
            Charge();
            var inner = file.Dictionary(file.Array(font.Get("DescendantFonts")).FirstOrDefault());
            var descriptor = file.Dictionary((inner ?? font).Get("FontDescriptor"));
            if (file.Dictionary(descriptor?.Get("FontFile2")) is not { Stream:not null,Number:not null } program) return fonts[font] = null;
            if (!programs.TryGetValue(program,out var use)) programs[program] = use = new();
            use.Fonts.Add((font,inner,descriptor!));
            return fonts[font] = use;
        }

        /// <summary>The letters of a page.</summary>
        internal void Take(ContentTrace trace,PdfPage page)
        {
            foreach (var run in trace.Runs)
                foreach (var mark in run.Marks)
                {
                    // It can be that other programs draw what this one does not read.
                    if (mark is ContentTrace.UnreadMark) pending.Push((page.Resources,true));
                    if (mark is not ContentTrace.TextMark { Font:{ Type3:null } font } text || Of(font.Definition) is not { } use) continue;
                    foreach (var letter in text.Letters)
                        if (known.Add((font.Definition,font.Composite ? -1-(int)letter.Glyph : text.Bytes[letter.At]))) font.Candidates(letter.Glyph,text.Bytes[letter.At],letter.Text,use.Glyphs);
                }
            pending.Push((page.Resources,false));
            Walk();
        }

        // The programs that a page or something else can draw with, and the fonts that they know. What is used behind a mask, in a
        // pattern or by a letter that is a drawing itself is not looked into.
        void Walk()
        {
            while (pending.TryPop(out var next))
            {
                if (!seen.Add(next)) continue;
                var (resources,aside) = next;
                foreach (var raw in Entries("Font")) Font(raw,aside);
                foreach (var raw in Entries("XObject"))
                    if (file.Dictionary(raw) is { Stream:not null } form && file.Name(form.Get("Subtype")) != "Image") pending.Push((file.ProgramResources(form,resources),aside));
                foreach (var raw in Entries("Pattern"))
                    if (file.Dictionary(raw) is { Stream:not null } cell) pending.Push((file.ProgramResources(cell,resources),true));
                foreach (var raw in Entries("ExtGState"))
                {
                    if (file.Dictionary(raw) is not { } state) continue;
                    if (file.Dictionary(file.Dictionary(state.Get("SMask"))?.Get("G")) is { Stream:not null } mask) pending.Push((file.ProgramResources(mask,resources),true));
                    if (file.Array(state.Get("Font")) is [var face,..]) Font(face,aside);
                }

                IEnumerable<object?> Entries(string category)
                {
                    foreach (var raw in file.Dictionary(resources.Get(category))?.Values ?? Enumerable.Empty<object?>())
                    {
                        Charge();
                        yield return raw;
                    }
                }

                void Font(object? raw,bool aside)
                {
                    if (file.Dictionary(raw) is not { } font) return;
                    if (font.ContainsKey("CharProcs")) pending.Push((file.Dictionary(font.Get("Resources")) ?? resources,true));
                    else if (Of(font) is { } use) use.Whole |= aside;
                }
            }
        }

        /// <summary>Store the fonts anew that take less room afterwards.</summary>
        /// <returns>How many bytes less they take.</returns>
        internal long Run()
        {
            foreach (var resources in drawn.Others) pending.Push((resources,true));
            Walk();
            // 12.7.3.3. What is typed into fields is set with these.
            var form = file.Dictionary(file.Catalog.Get("AcroForm"));
            foreach (var raw in file.Dictionary(file.Dictionary(form?.Get("DR"))?.Get("Font"))?.Values ?? Enumerable.Empty<object?>())
                if (file.Dictionary(raw) is { } font && Of(font) is { } use) use.Open = true;
            var tags = programs.Values.SelectMany(u => u.Fonts).Select(f => Tag(file.Name(f.Font.Get("BaseFont")))).ToHashSet();
            long saved = 0;
            foreach (var (program,use) in programs)
            {
                token.ThrowIfCancellationRequested();
                if (use.Open || !file.DataAvailable(program) || program.ExplicitCryptFilter != null) continue;
                using var part = file.Part();
                byte[] data;
                try { data = file.Decode(program); }
                catch (Exception e) when (e is InvalidDataException or NotSupportedException) { continue; }
                // Its name has to say that something is missing.
                bool named = use.Fonts.All(f => f.Font.Number != null && (f.Inner == null || f.Inner.Number != null) && f.Descriptor.Number != null &&
                    new[] { f.Font.Get("BaseFont"),(f.Inner ?? f.Font).Get("BaseFont"),f.Descriptor.Get("FontName") }.All(n => file.Name(n).Length != 0));
                if (TrueTypeCutting.Cut(data,use.Whole || !named ? null : use.Glyphs,out var kept) is not { } less) continue;
                var stream = ObjectPlan.Copy(program,"Filter","DecodeParms","Length","DL","F","FFilter","FDecodeParms");
                stream["Length1"] = (double)less.Length;
                PageOverlay.Stream(less,stream);
                if (stream.Stream!.Length > .95*program.Stream!.Length) continue;
                objects.Become(file.ReferenceTo(program),stream);
                saved += program.Stream.Length-stream.Stream.Length;
                if (kept == null) continue;
                // 9.9.2
                string tag = use.Fonts.Select(f => Tag(file.Name(f.Descriptor.Get("FontName")))).FirstOrDefault(t => t.Length != 0,"");
                for (int number = program.Number!.Value; tag.Length == 0; number++)
                {
                    string next = string.Create(6,number,(name,n) => { for (int i = 5; i >= 0; i--) (name[i],n) = ((char)('A'+n%26),n/26); });
                    if (tags.Add(next)) tag = next;
                }
                foreach (var (font,inner,descriptor) in use.Fonts)
                {
                    Rename(font,"BaseFont");
                    if (inner == null) continue;
                    Rename(inner,"BaseFont");
                    // 9.8.3.2
                    if (file.Dictionary(descriptor.Get("CIDSet")) is { Stream:not null } set) objects.Become(file.ReferenceTo(set),PageOverlay.Stream(Listed(inner,kept)));
                }
                foreach (var descriptor in use.Fonts.Select(f => f.Descriptor).Distinct()) Rename(descriptor,"FontName");

                void Rename(Dict owner,string key)
                {
                    var r = file.ReferenceTo(owner);
                    string name = objects.Name(objects.Dictionary(r)!.Get(key));
                    if (Tag(name).Length == 0) objects.Set(r,key,tag+"+"+name);
                }
            }
            return saved;
        }

        static string Tag(string name) => name.Length > 7 && name[6] == '+' && name.AsSpan(0,6).IndexOfAnyExceptInRange('A','Z') < 0 ? name[..6] : "";

        // One bit for each character that has a glyph.
        byte[] Listed(Dict font,IReadOnlySet<int> kept)
        {
            var map = file.Dictionary(font.Get("CIDToGIDMap")) is { Stream:not null } stored ? file.Decode(stored) : null;
            var characters = map == null ? kept : Enumerable.Range(0,map.Length/2).Where(c => 256*map[2*c]+map[2*c+1] is > 0 and var glyph && kept.Contains(glyph)).ToHashSet();
            var bits = new byte[(characters.Count == 0 ? 0 : characters.Max()/8)+1];
            foreach (int character in characters) bits[character/8] |= (byte)(128 >> character%8);
            return bits;
        }
    }
}
