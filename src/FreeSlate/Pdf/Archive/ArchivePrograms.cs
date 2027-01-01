using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>6.2 of ISO 19005-2. Everything that draws the pages, as an archive can have it: the programs, their resources, pictures and colors.</summary>
    internal void BuildArchivePrograms(ObjectPlan plan,PdfArchiveOptions options,ArchiveNotes notes,CancellationToken token) => new ArchivePrograms(this,new(file,plan),options,notes,token).Run();

    sealed partial class ArchivePrograms
    {
        // ISO 32000-1, table A.1.
        static readonly HashSet<string> Known = ["b","B","b*","B*","BDC","BI","BMC","BT","BX","c","cm","CS","cs","d","d0","d1","Do","DP","EI","EMC","ET","EX","f","F","f*","G","g","gs","h","i","ID","j","J",
            "K","k","l","m","M","MP","n","q","Q","re","RG","rg","ri","s","S","SC","sc","SCN","scn","sh","T*","Tc","Td","TD","Tf","Tj","TJ","TL","Tm","Tr","Ts","Tw","Tz","v","w","W","W*","y","'","\""];
        static readonly HashSet<string> Intents = ["RelativeColorimetric","AbsoluteColorimetric","Perceptual","Saturation"];
        static readonly HashSet<string> Blends = ["Normal","Compatible","Multiply","Screen","Overlay","Darken","Lighten","ColorDodge","ColorBurn","HardLight","SoftLight","Difference","Exclusion","Hue","Saturation","Color","Luminosity"];

        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfFile.PlannedObjects objects;
        readonly PdfArchiveOptions options;
        readonly ArchiveNotes notes;
        readonly CancellationToken token;
        readonly Reference catalog;
        readonly HashSet<Reference> seen = [];
        readonly Queue<Action> pending = new();
        readonly Dictionary<Dict,Reference> shared = new(ReferenceEqualityComparer.Instance);
        Interpreter reader = null!;
        int page, remaining = 20_000_000;

        internal ArchivePrograms(PdfDocument document,PdfFile.PlannedObjects objects,PdfArchiveOptions options,ArchiveNotes notes,CancellationToken token)
        {
            (this.document,this.objects,this.options,this.notes,this.token) = (document,objects,options,notes,token);
            file = document.file;
            catalog = file.ReferenceTo(file.Catalog);
            if (options.PressProfile is { } press && Kind(press,"prtr","mntr","spac") != 4) throw new ArgumentException("Expected an ICC profile of version 2 or 4 for cyan, magenta, yellow and black.",nameof(options));
            Intent();
        }

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF object graph limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        internal void Run()
        {
            for (page = 1; page <= document.PageCount; page++)
            {
                Charge();
                using var part = file.Part();
                var view = document.Page(page);
                reader = new(file,document.fonts,document.hidden,view,_ => null) { TraceToken = token };
                var id = file.ReferenceTo(view.Page);
                // 6.2.2. Every program has its resources at hand, without looking for them further up.
                var resources = Shared(view.Resources);
                if (objects.Dictionary(id)!.Get("Resources") is not Reference own || objects.Final(own) != resources) objects.Set(id,"Resources",resources);
                Resources(resources);
                if (reader.PageProgram().Program is { } program && Cleaned(program,resources) is { } next) objects.Set(id,"Contents",objects.Add(PageOverlay.Stream(next)));
                Group(id);
                foreach (var note in objects.Array(objects.Dictionary(id)!.Get("Annots")))
                {
                    var normal = objects.Dictionary(objects.Dictionary(note)?.Get("AP"))?.Get("N");
                    if (objects.Dictionary(normal) is not { } looks) continue;
                    foreach (var look in looks.Stream != null ? [normal] : looks.Values.ToArray())
                        if (look is Reference r && objects.Dictionary(r)?.Stream != null) Form(r,objects.Dictionary(file.Catalog.Get("AcroForm"))?.Get("DR") is { } form && objects.Dictionary(form) is { } fonts ? Shared(fonts) : resources);
                }
                while (pending.TryDequeue(out var step)) step();
            }
            Defaults();
        }

        // The same resources stay one object, however many pages use them.
        Reference Shared(Dict resources)
        {
            if (resources.Number != null) return objects.Final(file.ReferenceTo(resources));
            return shared.TryGetValue(resources,out var known) ? known : shared[resources] = objects.Add(ObjectPlan.Copy(resources));
        }

        void Resources(Reference r)
        {
            if (!seen.Add(r)) return;
            foreach (string category in new[] { "XObject","ExtGState","ColorSpace","Pattern","Shading","Font" })
            {
                if (objects.Dictionary(objects.Dictionary(r)!.Get(category)) is not { Stream:null } names) continue;
                if (names.Count == 0) continue;
                Charge();
                foreach (var (name,raw) in names.ToArray())
                {
                    Charge();
                    switch (category)
                    {
                        case "XObject" when raw is Reference item: Drawing(item,r); break;
                        case "ColorSpace": if (Space(raw,r,0) is var space && !PdfFile.PlannedObjects.Same(space,raw)) objects.Set(objects.Own(r,category)!.Value,name,space); break;
                        // What only stands here gets an object of its own, so that it can be changed.
                        case "ExtGState" or "Pattern" or "Shading" or "Font":
                            if (raw is not Reference own)
                            {
                                if (raw is not Dict { Stream:null } direct) break;
                                own = objects.Add(ObjectPlan.Copy(direct));
                                objects.Set(objects.Own(r,category)!.Value,name,own);
                            }
                            own = objects.Final(own);
                            if (category == "ExtGState") State(own,r);
                            else if (category == "Pattern") Pattern(own,r);
                            else if (category == "Shading") Shading(own,r);
                            else Font(own,r);
                            break;
                    }
                }
            }
        }

        // 6.2.9. Programs for printers are no drawings any more.
        void Drawing(Reference r,Reference resources)
        {
            r = objects.Final(r);
            if (objects.Dictionary(r) is not { Stream:not null } drawing) return;
            string kind = objects.Name(drawing.Get("Subtype"));
            if (kind == "Image") Picture(r,resources);
            else if (kind == "PS" || objects.Name(drawing.Get("Subtype2")) == "PS")
            {
                objects.Become(r,Blank());
                notes.Changed(PdfArchiveTopic.Content,page,"Commands that only a printer understood are left out.");
            }
            else Form(r,resources);
        }

        void Form(Reference r,Reference caller)
        {
            r = objects.Final(r);
            if (!seen.Add(r) || objects.Dictionary(r) is not { Stream:not null } form) return;
            if (objects.Name(form.Get("Subtype")) != "Form" && objects.Name(form.Get("PatternType")).Length == 0 && objects.Number(form.Get("PatternType")) == null) objects.Set(r,"Subtype","Form");
            foreach (string key in new[] { "OPI","PS","Subtype2" })
                if (form.ContainsKey(key)) objects.Set(r,key,null);
            if (form.ContainsKey("Ref"))
            {
                objects.Set(r,"Ref",null);
                notes.Changed(PdfArchiveTopic.Content,page,"A page of another document is only shown as it was when this one was made.");
            }
            var own = Owned(r,caller);
            Group(r);
            int there = page;
            pending.Enqueue(() =>
            {
                (int back,page) = (page,there);
                Resources(own);
                if (Cleaned(file.Decode(form),own) is { } next) objects.Rewrite(r,next);
                page = back;
            });
        }

        // 7.8.3. The resources a program names itself, or those of whoever draws it.
        Reference Owned(Reference stream,Reference caller)
        {
            var raw = objects.Dictionary(stream)!.Get("Resources");
            if (raw is Reference r && objects.Dictionary(r) is { Stream:null }) return objects.Final(r);
            if (objects.Dictionary(raw) is { Stream:null }) return objects.Own(stream,"Resources")!.Value;
            objects.Set(stream,"Resources",caller);
            return caller;
        }

        // 6.2.4.3. The space in which the parts of a group are mixed is a color space as well.
        void Group(Reference owner)
        {
            if (objects.Dictionary(objects.Dictionary(owner)!.Get("Group")) is not { Stream:null } group || group.Get("CS") is not { } raw) return;
            if (Certain(raw) is var next && !PdfFile.PlannedObjects.Same(next,raw)) objects.Set(objects.Own(owner,"Group")!.Value,"CS",next);
        }

        // 6.2.8. Pictures have no other versions, and nobody is asked to smooth them.
        void Picture(Reference r,Reference resources)
        {
            r = objects.Final(r);
            if (objects.Dictionary(r) is not { Stream:not null } picture) return;
            // The colors also depend on who draws it.
            if (picture.Get("ColorSpace") is { } raw && Space(raw,resources,0) is var space && !PdfFile.PlannedObjects.Same(space,raw)) objects.Set(r,"ColorSpace",space);
            if (!seen.Add(r)) return;
            foreach (string key in new[] { "Alternates","OPI" })
                if (picture.ContainsKey(key))
                {
                    objects.Set(r,key,null);
                    notes.Changed(PdfArchiveTopic.Picture,page,key == "OPI" ? "A picture does not say any more where a finer one is." : "Other versions of a picture, for instance for printing, are left out.");
                }
            if (objects.Resolve(picture.Get("Interpolate")) is true)
            {
                objects.Set(r,"Interpolate",null);
                notes.Changed(PdfArchiveTopic.Picture,page,"Nobody is asked any more to smooth a picture when it is enlarged.");
            }
            if (picture.Get("Intent") is { } intent && !Intents.Contains(objects.Name(intent))) objects.Set(r,"Intent",null);
            foreach (string key in new[] { "SMask","Mask" })
                if (picture.Get(key) is Reference mask && objects.Dictionary(mask)?.Stream != null) Picture(mask,resources);
            if (objects.Name(objects.Resolve(picture.Get("Filter")) is object?[] several ? several.LastOrDefault() : picture.Get("Filter")) == "JPXDecode") Jpx(r,picture);
        }

        // 6.2.5, 6.2.6 and 6.2.10. What only one device can do is not asked for.
        void State(Reference r,Reference resources)
        {
            if (objects.Dictionary(r) is not { Stream:null } state) return;
            if (state.Get("SMask") is { } raw && objects.Dictionary(raw) is { Stream:null } mask && mask.Get("G") is Reference group) Form(group,resources);
            if (!seen.Add(r)) return;
            bool screens = false;
            foreach (string key in new[] { "TR","TR2","HT","HTP","HTO" })
                if (state.ContainsKey(key) && (key == "TR" || objects.Name(state.Get(key)) != "Default"))
                {
                    screens |= key is "HT" or "TR" or "TR2" && objects.Name(state.Get(key)) != "Identity";
                    objects.Set(r,key,null);
                }
            if (screens) notes.Changed(PdfArchiveTopic.Color,page,"Settings for the dots of a certain printer are left out.");
            if (state.Get("RI") is { } intent && !Intents.Contains(objects.Name(intent))) objects.Set(r,"RI",null);
            if (state.Get("BM") is { } blend)
            {
                var wanted = objects.Resolve(blend) is object?[] several ? several.Select(objects.Name).ToArray() : [objects.Name(blend)];
                string chosen = wanted.FirstOrDefault(Blends.Contains) ?? "Normal";
                if (wanted is not [var only] || only != chosen) objects.Set(r,"BM",chosen);
            }
            // 6.2.4.2. Inks with a profile cannot leave out those that are nought.
            if (!Plain(4) && objects.Number(state.Get("OPM")) is > 0) objects.Set(r,"OPM",0);
        }

        void Pattern(Reference r,Reference resources)
        {
            if (objects.Dictionary(r) is not { } pattern) return;
            if (pattern.Stream != null)
            {
                Form(r,resources);
                return;
            }
            if (pattern.Get("Shading") is { } raw)
            {
                if (raw is Reference s) Shading(objects.Final(s),resources);
                else if (objects.Own(r,"Shading") is { } own) Shading(own,resources);
            }
            if (objects.Dictionary(pattern.Get("ExtGState")) is { Stream:null } && objects.Own(r,"ExtGState") is { } state) State(state,resources);
        }

        void Shading(Reference r,Reference resources)
        {
            if (objects.Dictionary(r) is { } shading && shading.Get("ColorSpace") is { } raw && Space(raw,resources,0) is var space && !PdfFile.PlannedObjects.Same(space,raw)) objects.Set(r,"ColorSpace",space);
        }

        // 9.6.5. The letters of these fonts are programs as well.
        void Font(Reference r,Reference resources)
        {
            if (objects.Dictionary(r) is not { Stream:null } font || objects.Name(font.Get("Subtype")) != "Type3" || !seen.Add(r)) return;
            var own = Owned(r,resources);
            int there = page;
            pending.Enqueue(() =>
            {
                (int back,page) = (page,there);
                Resources(own);
                foreach (var raw in objects.Dictionary(font.Get("CharProcs"))?.Values.ToArray() ?? [])
                    if (raw is Reference letter && seen.Add(letter = objects.Final(letter)) && objects.Dictionary(letter) is { Stream:not null } program && Cleaned(file.Decode(program),own) is { } next) objects.Rewrite(letter,next);
                page = back;
            });
        }

        // 6.2.2 and 6.2.6. A program without operators that nobody knows and names that stand for nothing. None if it is good as it is.
        byte[]? Cleaned(byte[] program,Reference resources)
        {
            var parts = new List<(int From,int To,string Text)>();
            var operations = reader.Operations(program,objects.Dictionary(resources)!,out bool complete,token);
            int depth = 0, most = 0;
            object? Named(string category,object? name) => name is string key ? objects.Dictionary(objects.Dictionary(resources)!.Get(category))?.Get(key) : null;
            foreach (var op in operations)
            {
                string? text = null;
                switch (op.Name)
                {
                    case "q": most = Math.Max(most,++depth); break;
                    case "Q": depth--; break;
                    case "g" or "G": Uses(resources,1); break;
                    case "rg" or "RG": Uses(resources,3); break;
                    case "k" or "K": Uses(resources,4); break;
                    case "cs" or "CS" when op.Operands is [string space] && space is "DeviceGray" or "DeviceRGB" or "DeviceCMYK": Uses(resources,Components(space)); break;
                    case "ri" when op.Operands is not [string intent] || !Intents.Contains(intent): text = ""; break;
                    case "Do" when objects.Dictionary(Named("XObject",op.Operands.LastOrDefault()))?.Stream == null: text = ""; break;
                    case "gs" when objects.Dictionary(Named("ExtGState",op.Operands.LastOrDefault())) == null: text = ""; break;
                    case "sh" when objects.Dictionary(Named("Shading",op.Operands.LastOrDefault())) == null: text = ""; break;
                    case "Tf" when op.Operands is [string name,_] && objects.Dictionary(Named("Font",name)) == null:
                        // 9.2.2. Readers take any font for it.
                        objects.Set(objects.Own(resources,"Font",create:true)!.Value,name,objects.Add(new Dict { ["Type"] = "Font",["Subtype"] = "Type1",["BaseFont"] = "Helvetica",["Encoding"] = "WinAnsiEncoding" }));
                        notes.Changed(PdfArchiveTopic.Font,page,"Text that named no font has got one.");
                        break;
                    case "BDC" or "DP" when op.Operands is [string tag,string list] && objects.Dictionary(Named("Properties",list)) == null: text = PdfFile.PdfName(tag)+(op.Name == "BDC" ? " BMC" : " MP"); break;
                    case "BI" when op.Image is { } image: text = Apart(image,resources); break;
                    case var unknown when !Known.Contains(unknown): text = ""; break;
                }
                if (text != null) parts.Add((op.Start,op.End,text));
            }
            if (most > 28) notes.Problem(PdfArchiveTopic.Content,page,"The program of the page keeps more settings at a time than an archive can.");
            if (!complete)
            {
                // 7.8.2. Nobody can tell what follows.
                int end = operations.Count == 0 ? 0 : operations[^1].End;
                if (end < program.Length) parts.Add((end,program.Length,"\n"));
                notes.Changed(PdfArchiveTopic.Content,page,"The damaged end of a program is left out.");
            }
            return parts.Count == 0 ? null : ProgramEdit.Spliced(program,parts);
        }

        // 6.1.10 and 6.2.8. A picture within a program that breaks a rule gets an object of its own.
        string? Apart(Dict image,Reference resources)
        {
            if (image.Get("ColorSpace") is { } raw)
            {
                var space = raw is string name && objects.Dictionary(objects.Dictionary(resources)!.Get("ColorSpace"))?.Get(name) is { } known ? known : raw;
                _ = Space(space,resources,0);
            }
            var filters = objects.Resolve(image.Get("Filter")) is object?[] several ? several.Select(objects.Name).ToArray() : image.ContainsKey("Filter") ? [objects.Name(image.Get("Filter"))] : [];
            if (objects.Resolve(image.Get("Interpolate")) is not true && !filters.Any(f => f is "LZWDecode" or "LZW" or "Crypt") && (image.Get("Intent") is not { } intent || Intents.Contains(objects.Name(intent)))) return null;
            var copy = ObjectPlan.Copy(image,"Interpolate","Intent","Length");
            copy.Stream = image.Stream;
            (copy["Type"],copy["Subtype"]) = ("XObject","Image");
            string Long(string filter) => filter switch { "AHx" => "ASCIIHexDecode", "A85" => "ASCII85Decode", "LZW" => "LZWDecode", "Fl" => "FlateDecode", "RL" => "RunLengthDecode", "CCF" => "CCITTFaxDecode", "DCT" => "DCTDecode", _ => filter };
            if (filters.Length != 0) copy["Filter"] = filters.Length == 1 ? Long(filters[0]) : filters.Select(f => (object?)Long(f)).ToArray();
            if (copy.Get("ColorSpace") is string brief)
                copy["ColorSpace"] = objects.Dictionary(objects.Dictionary(resources)!.Get("ColorSpace"))?.Get(brief) ?? brief switch { "G" => "DeviceGray", "RGB" => "DeviceRGB", "CMYK" => "DeviceCMYK", _ => brief };
            else if (objects.Resolve(copy.Get("ColorSpace")) is object?[] { Length:>1 } list)
                copy["ColorSpace"] = list.Select((v,i) => i > 1 ? v : v switch { "I" => "Indexed", "G" => "DeviceGray", "RGB" => "DeviceRGB", "CMYK" => "DeviceCMYK", _ => v }).ToArray();
            var own = objects.Own(resources,"XObject",create:true)!.Value;
            string key;
            int number = 1;
            do key = "Im"+number++; while (objects.Dictionary(own)!.ContainsKey(key));
            objects.Set(own,key,objects.Add(copy));
            return PdfFile.PdfName(key)+" Do";
        }
    }
}
