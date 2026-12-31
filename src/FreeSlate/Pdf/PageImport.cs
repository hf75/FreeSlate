using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Takes pages over from another document or doubles pages of the same one. Everything a page draws from is
    /// copied as it is stored, so text stays text and pictures keep their data. What a page only refers to is left
    /// behind: a link to a page that does not come along goes, and nothing brings such a page back in.</summary>
    sealed partial class PageImport
    {
        readonly PdfDocument target, source;
        readonly PdfFile from;
        readonly PdfFile.PlannedObjects origin, objects;
        readonly Reference catalog, sourceCatalog;
        readonly PdfImportOptions options;
        readonly CancellationToken token;
        // Pages of the same document go on sharing what is not theirs alone.
        readonly bool within;
        readonly int[] numbers;
        // The new pages by their numbers in the source.
        readonly Dictionary<int,Reference> taken = [];
        // New objects by the ones they stand for. Null for those that stay behind.
        readonly Dictionary<Reference,Reference?> copies = [];
        readonly Queue<(Reference From,Reference To)> pending = [];
        readonly Dictionary<Dict,Reference> inherited = new(ReferenceEqualityComparer.Instance);
        readonly Dictionary<int,List<(Reference From,Reference To)>> annotations = [];
        long bytes = 4L*PdfFile.Limit;
        int remaining = 20_000_000;

        /// <summary>Whether the target is a new document that gets everything the source says about itself.</summary>
        internal bool Alone { get; init; }

        /// <summary>Whether all documents that are joined are meant for the same output device.</summary>
        internal bool SameIntents { get; init; }

        /// <summary>Pages of the document that get what the others show, and the comments on it, instead of becoming new ones.</summary>
        internal IReadOnlyList<Reference>? Onto { get; init; }

        internal PageImport(PdfDocument target,PdfDocument source,PdfFile.PlannedObjects objects,IReadOnlyList<int> numbers,
            PdfImportOptions options,CancellationToken token)
        {
            source.CheckExtraction();
            if (source.HasXfa) throw new NotSupportedException("The pages of an XFA form come from its template and cannot be taken over.");
            if (numbers.Any(n => n < 1 || n > source.PageCount)) throw new ArgumentOutOfRangeException(nameof(numbers),$"Expected page numbers from 1 to {source.PageCount}.");
            if (numbers.Distinct().Count() != numbers.Count) throw new ArgumentException("A page is named twice.",nameof(numbers));
            (this.target,this.source,this.objects,this.options,this.token,this.numbers) = (target,source,objects,options,token,[..numbers]);
            from = source.file;
            within = from == objects.File;
            origin = new(from,null);
            catalog = objects.File.ReferenceTo(objects.File.Catalog);
            sourceCatalog = from.ReferenceTo(from.Catalog);
        }

        bool Whole => !within && numbers.Length == source.PageCount;

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF page import limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        /// <summary>The new pages in the order in which they were named. They are not in the page tree yet.</summary>
        /// <param name="pages">The pages of the document so far.</param>
        /// <param name="at">How many of them stand before the new ones.</param>
        internal IReadOnlyList<Reference> Run(IReadOnlyList<Reference> pages,int at)
        {
            foreach (int n in numbers)
            {
                var id = Onto?[taken.Count] ?? objects.Add(new Dict());
                taken.Add(n,id);
                if (!within) copies[origin.Final(from.ReferenceTo(source.pages[n-1].Page))] = id;
            }
            if (SameIntents && from.Catalog.Get("OutputIntents") is { } intended && objects.Dictionary(catalog)!.Get("OutputIntents") == null)
                objects.Set(catalog,"OutputIntents",Convert(intended));
            if (Onto == null) LoadFields();
            foreach (int n in numbers) SelectAnnotations(n);
            SelectFields();
            SelectTags();
            foreach (int n in numbers)
                if (Onto == null) objects.Fill(taken[n],Page(n));
                else Cover(taken[n],Page(n));
            foreach (int n in numbers) FillAnnotations(n);
            FillFields();
            FillTags(pages,at);
            if (Onto != null) TakeVersion();
            else if (!within)
            {
                TakeNames();
                TakeBookmarks(pages,at);
                TakeVersion();
                if (Alone) TakeDocument();
            }
            Drain();
            Flatten();
            FillLayers();
            return Array.ConvertAll(numbers,n => taken[n]);
        }

        void Drain()
        {
            while (pending.TryDequeue(out var next))
            {
                Charge();
                objects.Fill(next.To,Copy(origin.Resolve(next.From)));
            }
        }

        // Where a reference leads in the new place. Null if what it names does not come along.
        Reference? Mapped(Reference r)
        {
            r = origin.Final(r);
            if (copies.TryGetValue(r,out var known)) return known;
            if (within && !renewed.Contains(r)) return r;
            Charge();
            var value = origin.Resolve(r);
            Reference? result = null;
            if (value is Dict { Stream:null } d && !Movable(d)) { }
            else if (value is Dict { Stream:null } group && origin.Name(group.Get("Type")) == "OCG") result = Layer(group);
            else if (value != null)
            {
                result = objects.Add(null);
                pending.Enqueue((r,result.Value));
            }
            copies[r] = result;
            return result;
        }

        // Pages, tags, comments and fields only come along on their own account, never because something names them.
        bool Movable(Dict d)
        {
            if (source.numbers.ContainsKey(d)) return false;
            if (origin.Name(d.Get("Type")) is "Page" or "Pages" or "Catalog" or "StructTreeRoot" or "StructElem" or "DPart" or "Bead" or "Thread") return false;
            if (d.Get("Rect") != null && Interpreter.KnownAnnotation(origin.Name(d.Get("Subtype")))) return false;
            return d.Get("T") == null || d.Get("FT") == null && d.Get("Kids") == null && d.Get("Parent") == null;
        }

        // A value inside of an object, with its references as they are in the new place.
        object? Convert(object? value)
        {
            Charge();
            switch (value)
            {
                case Reference r: return Mapped(r) is { } there ? there : null;
                case Keyword: return null;
                case object?[] items: return Array.ConvertAll(items,Convert);
                case byte[] text:
                    if ((bytes -= text.Length) < 0) throw new InvalidDataException("PDF page import size limit.");
                    return text;
                case Dict d:
                    var copy = new Dict();
                    foreach (var (key,item) in d)
                        // 7.11.6. What a file says about itself in the columns of a portfolio, which stays behind.
                        if (!(key == "CI" && !within && d.ContainsKey("EF")) && Convert(item) is { } kept) copy[key] = kept;
                    return copy;
                default: return value;
            }
        }

        // An object of its own.
        object? Copy(object? value)
        {
            if (value is not Dict { Stream:{ } data } stream) return value is Dict { Stream:null } d && origin.Name(d.Get("Type")) == "Action" ? Action(d,0) : Convert(value);
            if (stream.OpenEmbedded != null || stream.OpenPrivateEmbedded != null)
                throw new NotSupportedException("An attachment protected for other recipients cannot be copied.");
            from.CheckAssetGrant(stream);
            if ((bytes -= data.Length) < 0) throw new InvalidDataException("PDF page import size limit.");
            var copy = new Dict();
            foreach (var (key,item) in stream)
                if (key is not ("Length" or "StructParent" or "StructParents") && Convert(item) is { } kept) copy[key] = kept;
            copy.Stream = data;
            // 7.4.10. The bytes in memory are decrypted. The filter would only select a key of the other file.
            object?[] List(string key) => origin.Resolve(stream.Get(key)) as object?[] ?? [stream.Get(key)];
            if (!within && origin.Name(List("Filter").FirstOrDefault()) == "Crypt")
                PdfFile.WholeFile.SetFilters(copy,List("Filter")[1..].Select(Convert).ToArray(),List("DecodeParms").Skip(1).Select(Convert).ToArray());
            else if (within) (copy.ExplicitCryptFilter,copy.ClearMetadata) = (stream.ExplicitCryptFilter,stream.ClearMetadata);
            NumberTags(stream,copy);
            return copy;
        }

        Dict Page(int number)
        {
            var page = source.pages[number-1];
            var copy = new Dict { ["Type"] = "Page" };
            foreach (var (key,value) in page.Page)
                switch (key)
                {
                    // What the page has in its document and not on its own.
                    case "Type" or "Parent" or "B" or "DPart" or "StructParents" or "Annots": break;
                    case "SeparationInfo":
                        // 14.11.4. The plates of a separated page only make sense together.
                        if (!within && origin.Array(origin.Dictionary(value)?.Get("Pages")).All(p => origin.Dictionary(p) is { } plate &&
                            source.numbers.TryGetValue(plate,out int n) && taken.ContainsKey(n))) copy[key] = Convert(value);
                        break;
                    case "AA":
                        if (Events(value) is { } events) copy[key] = events;
                        break;
                    default:
                        if (Convert(value) is { } kept) copy[key] = kept;
                        break;
                }
            // 7.7.3.4. What it has from the page tree, it gets itself.
            if (origin.Dictionary(page.Page.Get("Resources")) is not { Stream:null }) copy["Resources"] = Shared(page.Resources);
            if (!Box("MediaBox")) copy["MediaBox"] = Numbers(page.MediaBox);
            if (!Box("CropBox"))
                if (page.HasCrop) copy["CropBox"] = Numbers(page.CropBox);
                else copy.Remove("CropBox");
            if (page.Rotation == 0) copy.Remove("Rotate");
            else copy["Rotate"] = page.Rotation;
            if (pageKeys.TryGetValue(number,out int tagged)) copy["StructParents"] = tagged;
            if (annotations[number].Count != 0) copy["Annots"] = annotations[number].Select(a => (object?)a.To).ToArray();
            if (!within && !Alone && !SameIntents && !copy.ContainsKey("OutputIntents") && Intents.Value is { } intents) copy["OutputIntents"] = Convert(intents);
            return copy;

            bool Box(string key) => origin.Resolve(page.Page.Get(key)) is object?[] { Length:4 } box && box.All(v => origin.Number(v) != null);
            static object?[] Numbers(double[] box) => box.Select(v => (object?)v).ToArray();
        }

        // A page that shows something else from now on. What leads to it and what can be done on it stays.
        void Cover(Reference page,Dict shown)
        {
            var before = objects.Dictionary(page)!;
            object?[] notes = [..objects.Array(before.Get("Annots")),..objects.Array(shown.Get("Annots"))];
            string[] kept = ["Type","Parent","AA","B","DPart","Trans","Dur","PresSteps",..before.ContainsKey("Tabs") ? new[] { "Tabs" } : []];
            foreach (string key in before.Keys.Except(kept).Except(shown.Keys).ToArray()) objects.Set(page,key,null);
            foreach (var (key,value) in shown)
                if (!kept.Contains(key)) objects.Set(page,key,value);
            objects.Set(page,"Annots",notes.Length == 0 ? null : notes);
            // 7.7.3.4. What the page tree says about the old content must not concern the new one.
            tree ??= new(objects,catalog);
            if (shown.Get("Rotate") == null && tree.Effective(page,"Rotate") != null) objects.Set(page,"Rotate",0);
            if (shown.Get("CropBox") == null && tree.Effective(page,"CropBox") != null) objects.Set(page,"CropBox",shown.Get("MediaBox"));
        }
        PdfFile.PageArrangement? tree;

        // 14.11.5. For which device the colours of the pages are meant, if the document they come to does not say the same.
        Lazy<object?> Intents => intents ??= new(() => from.Catalog.Get("OutputIntents") is { } own && string.CompareOrdinal(Edition,"2.0") >= 0 &&
            !Alike(own,objects.Dictionary(catalog)!.Get("OutputIntents")) ? own : null);
        Lazy<object?>? intents;

        // Resources of several pages stay one object.
        Reference Shared(Dict resources)
        {
            if (resources.Number != null && Mapped(from.ReferenceTo(resources)) is { } own) return own;
            if (inherited.TryGetValue(resources,out var known)) return known;
            var id = objects.Add(null);
            inherited.Add(resources,id);
            objects.Fill(id,Convert(resources));
            return id;
        }

        void SelectAnnotations(int number)
        {
            var list = new List<(Reference,Reference)>();
            annotations.Add(number,list);
            foreach (var raw in origin.Array(source.pages[number-1].Page.Get("Annots")))
            {
                Charge();
                if (raw is not Reference r || origin.Dictionary(r) is not { Stream:null } note) continue;
                r = origin.Final(r);
                string type = origin.Name(note.Get("Subtype"));
                if (Onto != null && type is "Link" or "Widget" or "TrapNet") continue;
                if (!options.Comments && (PdfFile.IsMarkup(type) || type == "Popup") || type == "Link" && Dead(note)) continue;
                // In a damaged file an annotation can stand on two pages.
                if (copies.ContainsKey(r)) continue;
                if (type == "Widget" && Signed(r))
                {
                    // 12.8. A signature vouches for the document it was made in. What is seen of it stays on the page.
                    flattened.Add((number,note));
                    continue;
                }
                var id = objects.Add(new Dict());
                list.Add((r,id));
                copies[r] = id;
            }
        }

        // A link that has nothing to do in the new place.
        bool Dead(Dict link) => link.Get("Dest") is { } place ? Destination(place) == null : link.Get("A") is { } action && Action(action,0) == null;

        void FillAnnotations(int number)
        {
            foreach (var (r,id) in annotations[number])
            {
                Charge();
                var note = origin.Dictionary(r)!;
                var copy = new Dict();
                foreach (var (key,value) in note)
                {
                    object? next = key switch
                    {
                        // Its place in the form follows with the fields.
                        "StructParent" or "Kids" => null,
                        "Parent" => origin.Name(note.Get("Subtype")) == "Popup" ? Convert(value) : null,
                        "P" => taken[number],
                        "Dest" => Destination(value),
                        "A" or "PA" => Action(value,0),
                        "AA" => Events(value),
                        "DA" => LocalFonts(value),
                        "Lock" => Lock(value),
                        _ => Convert(value)
                    };
                    if (next != null) copy[key] = next;
                }
                // 12.5.6.2. A reply whose comment stays behind stands for itself.
                if (note.Get("IRT") != null && copy.Get("IRT") == null) copy.Remove("RT");
                if (annotationKeys.TryGetValue(r,out int tagged)) copy["StructParent"] = tagged;
                objects.Fill(id,copy);
            }
        }

        // 12.3.2. A place as an array that names its page. Null if the page does not come along.
        object? Destination(object? raw)
        {
            // In the same document every place stays where it is.
            if (within) return Convert(raw);
            for (int i = 0; i < 32; i++)
                switch (origin.Resolve(raw))
                {
                    case string name: raw = source.destinations.GetValueOrDefault((name,true)); break;
                    case byte[] text: raw = source.destinations.GetValueOrDefault((Encoding.Latin1.GetString(text),false)); break;
                    case Dict { Stream:null } d when d.Get("F") == null && origin.Name(d.Get("S")) is "" or "GoTo": raw = d.Get("D"); break;
                    case object?[] { Length:>=2 } items when origin.Dictionary(items[0]) is { } page && source.numbers.TryGetValue(page,out int number):
                        if (!taken.TryGetValue(number,out var id)) return null;
                        var copy = Array.ConvertAll(items,Convert);
                        copy[0] = id;
                        return copy;
                    default: return null;
                }
            return null;
        }

        readonly Dictionary<Reference,object?> actions = [];
        bool scripts;

        // 12.6. An action as it is in the new place, without those that have nothing left to do. Null if nothing is left.
        object? Action(object? raw,int depth)
        {
            Charge();
            if (depth > 48) return null;
            if (raw is not Reference r) return origin.Dictionary(raw) is { Stream:null } direct ? Action(direct,depth) : null;
            r = origin.Final(r);
            if (actions.TryGetValue(r,out var known)) return known;
            // An action that follows itself ends there.
            actions[r] = null;
            if (origin.Dictionary(r) is not { Stream:null } action) return null;
            var made = Action(action,depth);
            return actions[r] = made is Dict d ? objects.Add(d) : made;
        }

        object? Action(Dict action,int depth)
        {
            object? rest = null;
            if (origin.Resolve(action.Get("Next")) is object?[] several)
            {
                var kept = several.Select(a => Action(a,depth+1)).Where(a => a != null).ToArray();
                rest = kept.Length switch { 0 => null, 1 => kept[0], _ => kept };
            }
            else if (action.Get("Next") is { } next) rest = Action(next,depth+1);
            string kind = origin.Name(action.Get("S"));
            var copy = new Dict();
            foreach (var (key,value) in action)
            {
                object? kept = key switch
                {
                    "Next" => null,
                    "D" when kind == "GoTo" => Destination(value),
                    "Fields" when kind is "ResetForm" or "SubmitForm" => FieldList(value),
                    "T" when kind == "Hide" => FieldList(value),
                    "URI" when kind == "URI" => Address(value),
                    _ => Convert(value)
                };
                if (kept != null) copy[key] = kept;
            }
            scripts |= kind == "JavaScript";
            bool lost = kind switch
            {
                "GoTo" => copy.Get("D") == null,
                "GoToDp" => copy.Get("Dp") == null,
                // 12.4.3. Articles do not come along.
                "Thread" => !within && action.Get("F") == null,
                "Rendition" => action.Get("AN") != null && copy.Get("AN") == null,
                "Movie" => action.Get("Annotation") != null && copy.Get("Annotation") == null,
                "GoTo3DView" or "RichMediaExecute" => copy.Get("TA") == null,
                "Hide" => copy.Get("T") is null or object?[] { Length:0 },
                "SetOCGState" => !Layers(),
                "ResetForm" or "SubmitForm" => copy.Get("Fields") is object?[] { Length:0 } && !Everything(),
                _ => false
            };
            // 12.6.4.2. The tag a place belongs to.
            if (kind == "GoTo" && origin.Array(action.Get("SD")) is { Length:>0 } && (copy.Get("SD") as object?[])?[0] == null) copy.Remove("SD");
            if (lost) return objects.Following(rest);
            if (rest != null) copy["Next"] = rest;
            return copy;

            // 12.6.4.13. Operators with the layers they concern. False where no layer is left.
            bool Layers()
            {
                if (copy.Get("State") is not object?[] items) return false;
                var left = items.Where(i => i != null).ToArray();
                copy["State"] = left;
                return left.Any(i => i is Reference);
            }
            // Without the fields it left out it concerns all of them.
            bool Everything()
            {
                int flags = (int)(origin.Number(action.Get("Flags")) ?? 0);
                if ((flags & 1) == 0) return false;
                copy.Remove("Fields");
                copy["Flags"] = flags & ~1;
                return true;
            }
        }

        // 12.6.4.8. An address can be given in relation to one that the document as a whole names.
        object? Address(object? raw)
        {
            if (within || Alone || origin.Resolve(raw) is not byte[] own || origin.Resolve(origin.Dictionary(from.Catalog.Get("URI"))?.Get("Base")) is not byte[] top) return Convert(raw);
            return Uri.TryCreate(Encoding.Latin1.GetString(own),UriKind.Absolute,out _) || !Uri.TryCreate(Encoding.Latin1.GetString(top),UriKind.Absolute,out var start) ||
                !Uri.TryCreate(start,Encoding.Latin1.GetString(own),out var full) ? own : Encoding.ASCII.GetBytes(full.AbsoluteUri);
        }

        // 12.6.3. What happens on events.
        object? Events(object? raw)
        {
            if (origin.Dictionary(raw) is not { Stream:null } events) return null;
            var copy = new Dict();
            foreach (var (name,action) in events)
                if (Action(action,0) is { } kept) copy[name] = kept;
            return copy.Count == 0 ? null : copy;
        }

        // What has to be drawn on the page itself because it has no meaning as an annotation any more.
        readonly List<(int Page,Dict Note)> flattened = [];

        void Flatten()
        {
            foreach (var group in flattened.GroupBy(f => f.Page))
            {
                var overlay = new PageOverlay(objects,taken[group.Key],objects.Dictionary(taken[group.Key])!.Get("Resources"));
                foreach (var (_,note) in group)
                {
                    int flags = (int)(origin.Number(note.Get("F")) ?? 0);
                    if ((flags & (2 | 32)) != 0 || from.Rectangle(note.Get("Rect")) is not [var x,var y,var right,var top] rect || right <= x || top <= y) continue;
                    if (origin.Dictionary(note.Get("AP"))?.Get("N") is not Reference form || origin.Dictionary(form) is not { Stream:not null } program ||
                        PageOverlay.Placement(from,program,rect) is not { } matrix || Mapped(form) is not { } own) continue;
                    Drain();
                    if (objects.Name(objects.Dictionary(own)!.Get("Subtype")) != "Form") objects.Set(own,"Subtype","Form");
                    overlay.Over.Append("q\n").Append(PageOverlay.Numbers(matrix)).Append(" cm\n").Append(overlay.Use("XObject",own,"Fm")).Append(" Do\nQ\n");
                }
                overlay.Write(source.Isolation(group.Key,token));
            }
        }

        string Edition
        {
            get
            {
                string edition = objects.File.Version;
                if (objects.Dictionary(catalog)!.Get("Version") is string declared && string.CompareOrdinal(declared,edition) > 0) edition = declared;
                return string.CompareOrdinal(source.Version,edition) > 0 ? source.Version : edition;
            }
        }

        // The version and the extensions that what comes along may need.
        void TakeVersion()
        {
            string edition = Edition;
            if (string.CompareOrdinal(edition,objects.File.Version) > 0) objects.Set(catalog,"Version",edition);
            if (origin.Dictionary(from.Catalog.Get("Extensions")) is not { Stream:null } extensions) return;
            foreach (var (name,value) in extensions)
                if (name != "Type" && objects.Dictionary(objects.Dictionary(catalog)!.Get("Extensions"))?.ContainsKey(name) != true && Convert(value) is { } kept)
                    objects.Set(objects.Own(catalog,"Extensions",create:true)!.Value,name,kept);
        }

        // Whether a value of the source says the same as one of the target.
        bool Alike(object? left,object? right) => origin.Alike(left,objects,right,Charge);
    }

    (int Save,int Restore)? Isolation(int number,CancellationToken token)
    {
        var page = Page(number);
        var reader = new Interpreter(file,fonts,hidden,page,_ => null);
        return reader.PageProgram().Program is { } program ? reader.Isolation(program,page.Resources,token) : null;
    }
}
