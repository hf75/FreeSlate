using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Takes out of the document what it holds besides the programs of its pages and what nobody sees on them: the
    /// properties, files, scripts, what programs have kept for themselves, and what nothing uses.</summary>
    sealed class HiddenObjects
    {
        // The place where something stands. What the entries of a dictionary mean depends on it.
        enum Role { Other, Map, Catalog, Form, Tree, Node, Page, Note, Faces, Looks, Media, Field, Bookmark, Step, Element, Part, Resources, Drawings, Drawing, Lists, List }

        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfFile.PlannedObjects objects;
        readonly PdfHiddenData which;
        readonly HiddenFindings found;
        readonly CancellationToken token;
        readonly Reference catalog;
        readonly ResourceUse? use;
        readonly IReadOnlyDictionary<Dict,HashSet<string>> unnamed;
        readonly HashSet<Reference> layers;
        readonly Dictionary<Reference,Role> visited = [];
        readonly Dictionary<Dict,List<string>> idle = new(ReferenceEqualityComparer.Instance);
        readonly Queue<(Reference Item,Role Role)> pending = new();
        int? page;
        int remaining = 20_000_000;

        /// <param name="use">What the pages use of their resources, if it matters.</param>
        /// <param name="unnamed">The names of resources that programs have given up.</param>
        /// <param name="layers">The layers that go.</param>
        internal HiddenObjects(PdfDocument document,PdfFile.PlannedObjects objects,PdfHiddenData which,ResourceUse? use,IReadOnlyDictionary<Dict,HashSet<string>> unnamed,
            HashSet<Reference> layers,HiddenFindings found,CancellationToken token)
        {
            (this.document,this.objects,this.which,this.use,this.unnamed,this.layers,this.found,this.token) = (document,objects,which,use,unnamed,layers,found,token);
            file = document.file;
            catalog = file.ReferenceTo(file.Catalog);
        }

        bool Wants(PdfHiddenData kind) => (which & kind) != 0;

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF object graph limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        internal void Run()
        {
            // Links and tags name pages that have their own turn.
            foreach (var p in document.pages) visited[file.ReferenceTo(p.Page)] = Role.Page;
            for (int number = 1; number <= document.PageCount; number++)
            {
                page = number;
                using var part = file.Part();
                var id = file.ReferenceTo(document.Page(number).Page);
                Visit(id,Role.Page);
                for (var above = objects.Dictionary(id)!.Get("Parent"); above is Reference r && visited.TryAdd(objects.Final(r),Role.Node); above = objects.Dictionary(r)?.Get("Parent"))
                    Visit(objects.Final(r),Role.Node);
                Drain();
            }
            page = null;
            Properties();
            Visit(catalog,Role.Catalog);
            Drain();
            Layers();
        }

        void Drain()
        {
            while (pending.TryDequeue(out var next)) Visit(next.Item,next.Role);
        }

        void Enter(Reference r,Role role)
        {
            r = objects.Final(r);
            // Something can be reached on several ways, and only one of them says what it is.
            if (visited.TryGetValue(r,out var known) && (known == role || known != Role.Other)) return;
            visited[r] = role;
            pending.Enqueue((r,role));
        }

        void Visit(Reference r,Role role)
        {
            Charge();
            switch (objects.Resolve(r))
            {
                case object?[] items:
                    if (Settled(items,role,0) is var rest && !ReferenceEquals(rest,items)) objects.Become(r,rest);
                    break;
                case Dict d:
                    role = Exactly(d,role);
                    if (role == Role.Drawing) Picture(r,d);
                    foreach (var (key,raw) in d.ToArray())
                        if (Entry(d,key,raw,role,0) is var next && !PdfFile.PlannedObjects.Same(next,raw)) objects.Set(r,key,next);
                    break;
            }
        }

        // What an object says itself about what it is.
        Role Exactly(Dict d,Role role)
        {
            if (role == Role.Looks) return d.Stream != null ? Role.Drawing : Role.Drawings;
            if (role == Role.Other && d.Stream != null && objects.Name(d.Get("Subtype")) is "Form" or "Image") return Role.Drawing;
            // 12.7.4.1. A field with a single box is the box as well.
            return role == Role.Field && objects.Name(d.Get("Subtype")) == "Widget" ? Role.Note : role;
        }

        // A value as it is afterwards. The same one if nothing about it changes.
        object? Settled(object? raw,Role role,int depth)
        {
            if (raw is Reference r)
            {
                Enter(r,role);
                return raw;
            }
            if (raw is not (object?[] or Dict)) return raw;
            Charge();
            if (depth > 80) throw new InvalidDataException("PDF nesting limit.");
            if (raw is object?[] items)
            {
                object?[]? list = null;
                for (int i = 0; i < items.Length; i++)
                    if (Settled(items[i],role,depth+1) is var next && !PdfFile.PlannedObjects.Same(next,items[i])) (list ??= (object?[])items.Clone())[i] = next;
                return list ?? items;
            }
            var d = (Dict)raw;
            role = Exactly(d,role);
            Dict? copy = null;
            foreach (var (key,value) in d)
            {
                var next = Entry(d,key,value,role,depth+1);
                if (PdfFile.PlannedObjects.Same(next,value)) continue;
                copy ??= ObjectPlan.Copy(d);
                if (next == null) copy.Remove(key);
                else copy[key] = next;
            }
            return copy ?? d;
        }

        // An entry of a dictionary as it is afterwards. Null if it goes.
        object? Entry(Dict owner,string key,object? raw,Role role,int depth)
        {
            // These have names for keys, which mean nothing.
            switch (role)
            {
                case Role.Map: return Settled(raw,Role.Other,depth);
                case Role.Drawings: return Settled(raw,Role.Drawing,depth);
                case Role.Faces: return Settled(raw,Role.Looks,depth);
                case Role.Lists: return Settled(raw,Role.List,depth);
                case Role.Resources: return Names(key,raw,depth);
            }
            if (Goes(owner,key,raw,role)) return null;
            switch (role,key)
            {
                case (Role.Catalog,"OpenAction"): return objects.Resolve(raw) is Dict ? Actions(raw,alone:true) : raw;
                case (Role.Catalog or Role.Page or Role.Field,"AA"): return objects.Events(raw,(_,action) => Actions(action,alone:true));
                // Moving the mouse is enough for some of the events, others need nobody at all.
                case (Role.Note,"AA"): return objects.Events(raw,(name,action) => Actions(action,name is not ("D" or "U")));
                case (Role.Note or Role.Bookmark,"A"):
                case (Role.Note or Role.Step,"PA"):
                case (Role.Step,"NA"): return Actions(raw,alone:false);
                case (Role.Catalog,"Names"): return Trees(raw);
                case (Role.Catalog,"Requirements"): return Requirements(raw);
                case (Role.Catalog,"Threads"): Articles(raw); return raw;
                case (Role.Catalog,"ViewerPreferences"): return Wants(PdfHiddenData.Metadata) ? Without(raw,"DisplayDocTitle") : raw;
                case (Role.Catalog,"MarkInfo"): return Wants(PdfHiddenData.Metadata) ? Without(raw,"UserProperties") : raw;
                case (Role.Element,"A"): return Attributes(raw);
                case (Role.Tree,"ClassMap"): return Classes(raw);
            }
            return raw is Reference or Dict or object?[] && Inner(role,key) is { } inner ? Settled(raw,inner,depth) : raw;
        }

        // What a dictionary leads to that has to be looked at. Null for everything that says nothing of its own, or has its turn elsewhere.
        static Role? Inner(Role role,string key) => (role,key) switch
        {
            (Role.Catalog,"AcroForm") => Role.Form,
            (Role.Catalog,"StructTreeRoot") => Role.Tree,
            (Role.Catalog,"Outlines") => Role.Bookmark,
            (Role.Catalog,"DPartRoot") => Role.Part,
            (Role.Catalog or Role.Page,"OutputIntents") => Role.Other,
            (Role.Page or Role.Node or Role.Form or Role.Drawing,"Resources" or "DR") => Role.Resources,
            (Role.Page,"Annots") => Role.Note,
            (Role.Page,"Thumb") or (Role.Note,"RO") => Role.Drawing,
            (Role.Page,"PresSteps") or (Role.Step,"Next") => Role.Step,
            (Role.Page,"Group") => Role.Other,
            (Role.Note,"AP") => Role.Faces,
            (Role.Note,"MK") => Role.Other,
            (Role.Note,"3DD" or "RichMediaSettings" or "RichMediaContent") or (Role.Media,"3DD" or "Activation" or "Configurations" or "Instances" or "Asset") => Role.Media,
            (Role.Note or Role.Field,"Kids") or (Role.Form,"Fields") => Role.Field,
            (Role.Bookmark,"First" or "Next") => Role.Bookmark,
            (Role.Tree or Role.Element,"K") => Role.Element,
            (Role.Part,"DPartRootNode" or "DParts") => Role.Part,
            (Role.Drawing,"SMask" or "Mask") => Role.Drawing,
            (Role.Drawing,"ColorSpace" or "Alternates" or "Group") => Role.Other,
            (Role.Other,"Resources") => Role.Resources,
            (Role.Other,"CharProcs" or "Colorants" or "Solidities" or "DotGain") => Role.Map,
            (Role.Other,not ("Parent" or "P" or "Pg" or "OC")) => Role.Other,
            _ => null
        };

        // Whether an entry goes. What it says is told.
        bool Goes(Dict owner,string key,object? raw,Role role)
        {
            switch (key)
            {
                case "Metadata" when Wants(PdfHiddenData.Metadata) && objects.Dictionary(raw) is { Stream:not null }:
                    Tell(PdfHiddenData.Metadata,"XMP metadata");
                    return true;
                case "LastModified" when Wants(PdfHiddenData.Metadata) && role is Role.Page or Role.Drawing && (Wants(PdfHiddenData.PrivateData) || !owner.ContainsKey("PieceInfo")):
                    // Another step can have set it to this moment.
                    if (Said(owner.Number == null ? raw : file.Dictionary(file.ReferenceTo(owner))?.Get(key)) is { Length:>0 } date) Tell(PdfHiddenData.Metadata,"Changed: "+date);
                    return true;
                case "DPM" when Wants(PdfHiddenData.Metadata) && role == Role.Part:
                    Tell(PdfHiddenData.Metadata,"Part of the document: "+Said(raw));
                    return true;
                case "AF" when Wants(PdfHiddenData.Attachments):
                case "MCAF" when Wants(PdfHiddenData.Attachments) && role == Role.List:
                    foreach (var one in objects.Resolve(raw) is object?[] several ? several : [raw]) Tell(PdfHiddenData.Attachments,FileName(one));
                    return true;
                case "Collection" when Wants(PdfHiddenData.Attachments) && role == Role.Catalog:
                case "PageMode" when Wants(PdfHiddenData.Attachments) && role == Role.Catalog && objects.Name(raw) == "UseAttachments": return true;
                case "CO" when Wants(PdfHiddenData.Scripts) && role == Role.Form: return true;
                case "OnInstantiate" when Wants(PdfHiddenData.Scripts) && role == Role.Media:
                    Tell(PdfHiddenData.Scripts,HiddenFindings.Beginning(Said(raw)));
                    return true;
                case "Scripts" when Wants(PdfHiddenData.Scripts) && role == Role.Media:
                    foreach (var one in objects.Array(raw)) Tell(PdfHiddenData.Scripts,FileName(one));
                    return true;
            }
            if (!Wants(PdfHiddenData.PrivateData)) return false;
            switch (key)
            {
                case "PieceInfo" when objects.Dictionary(raw) is { Stream:null } pieces:
                    foreach (string program in pieces.Keys) Tell(PdfHiddenData.PrivateData,"Data of a program: "+program);
                    return true;
                case "Thumb" when role == Role.Page:
                    Tell(PdfHiddenData.PrivateData,"Small picture of the page");
                    return true;
                case "SpiderInfo" when role == Role.Catalog:
                case "ID" or "PZ" when role is Role.Page or Role.Drawing:
                    Tell(PdfHiddenData.PrivateData,"Web capture");
                    return true;
                case "TemplateInstantiated" when role == Role.Page: return true;
                case "OPI" when role == Role.Drawing:
                    Tell(PdfHiddenData.PrivateData,"Where a picture is kept: "+Said(raw));
                    return true;
            }
            // Annex E. Any program can add entries of its own.
            if (!(role switch
            {
                Role.Catalog => CatalogKeys, Role.Page => PageKeys, Role.Node => NodeKeys, Role.Drawing when objects.Name(owner.Get("Subtype")) is var kind => kind == "Image" ? ImageKeys : kind == "Form" ? FormKeys : null,
                _ => null
            } is { } known && !known.Contains(key))) return false;
            Tell(PdfHiddenData.PrivateData,key+": "+Said(raw));
            return true;
        }

        // ISO 32000-2, Tables 5, 29, 30, 31, 87, 93 and 143, and what programs write in their place.
        static readonly HashSet<string> CatalogKeys = ["Type","Version","Extensions","Pages","PageLabels","Names","Dests","ViewerPreferences","PageLayout","PageMode","Outlines","Threads",
            "OpenAction","AA","URI","AcroForm","Metadata","StructTreeRoot","MarkInfo","Lang","SpiderInfo","OutputIntents","PieceInfo","OCProperties","Perms","Legal","Requirements","Collection",
            "NeedsRendering","DSS","AF","DPartRoot"];
        static readonly HashSet<string> PageKeys = ["Type","Parent","LastModified","Resources","MediaBox","CropBox","BleedBox","TrimBox","ArtBox","BoxColorInfo","Contents","Rotate","Group","Thumb",
            "B","Dur","Trans","Annots","AA","Metadata","PieceInfo","StructParents","ID","PZ","SeparationInfo","Tabs","TemplateInstantiated","PresSteps","UserUnit","VP","AF","OutputIntents","DPart"];
        static readonly HashSet<string> NodeKeys = [..PageKeys,"Kids","Count"];
        static readonly HashSet<string> StreamKeys = ["Length","Filter","DecodeParms","F","FFilter","FDecodeParms","DL"];
        static readonly HashSet<string> ImageKeys = [..StreamKeys,"Type","Subtype","Width","Height","ColorSpace","BitsPerComponent","Intent","ImageMask","Mask","Decode","Interpolate","Alternates",
            "SMask","SMaskInData","Matte","Name","StructParent","ID","OPI","Metadata","OC","AF","Measure","PtData","W","H","CS","BPC","IM","D","DP","I"];
        static readonly HashSet<string> FormKeys = [..StreamKeys,"Type","Subtype","FormType","BBox","Matrix","Resources","Group","Ref","Metadata","PieceInfo","LastModified","StructParent","StructParents",
            "OPI","OC","Name","AF","Measure","PtData"];

        void Tell(PdfHiddenData kind,string text) => found.Add(kind,page,text.TrimEnd(' ',':'));

        string FileName(object? raw) => objects.Dictionary(raw) is { } spec ? file.Text(objects.Resolve(spec.Get("UF")) ?? objects.Resolve(spec.Get("F"))) : file.Text(objects.Resolve(raw));

        // What a value says, in short.
        string Said(object? raw)
        {
            var text = new StringBuilder();
            int left = 200;
            Add(raw,0);
            return text.ToString();

            void Add(object? value,int depth)
            {
                if (--left < 0 || text.Length > 1000 || depth > 6) return;
                switch (objects.Resolve(value))
                {
                    case null: break;
                    case byte[] bytes: text.Append(Date(bytes) ?? file.Text(bytes)); break;
                    case string name: text.Append(name); break;
                    case double number: text.Append(number.ToString(System.Globalization.CultureInfo.InvariantCulture)); break;
                    case bool truth: text.Append(truth ? "true" : "false"); break;
                    case object?[] items:
                        for (int i = 0; i < items.Length; i++)
                        {
                            if (i != 0) text.Append(' ');
                            Add(items[i],depth+1);
                        }
                        break;
                    case Dict { Stream:not null } stream:
                        try { text.Append(file.Text(file.Decode(stream))); }
                        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { }
                        break;
                    case Dict d:
                        bool first = true;
                        foreach (var (key,item) in d)
                        {
                            if (item is null || key == "Type") continue;
                            if (!first) text.Append(", ");
                            first = false;
                            text.Append(key).Append(": ");
                            Add(item,depth+1);
                        }
                        break;
                }
            }
        }

        string? Date(byte[] bytes)
        {
            if (bytes.Length is < 6 or > 128 || bytes[0] != 'D' || bytes[1] != ':' || PdfMetadataDate.Parse(file.Text(bytes),pdfOnly:true) is not { } date) return null;
            var text = new StringBuilder(date.Year.ToString("0000"));
            if (date.Month is int month) text.Append('-').Append(month.ToString("00"));
            if (date.Day is int day) text.Append('-').Append(day.ToString("00"));
            if (date.Hour is int hour) text.Append(' ').Append(hour.ToString("00")).Append(':').Append((date.Minute ?? 0).ToString("00"));
            return text.ToString();
        }

        object? Without(object? raw,string key)
        {
            if (objects.Dictionary(raw) is not { Stream:null } d || !d.ContainsKey(key)) return raw;
            var copy = ObjectPlan.Copy(d,key);
            return copy.Count == 0 ? null : copy;
        }

        // 14.3.3. The properties of the document, and the number that tells it from others.
        void Properties()
        {
            if (!Wants(PdfHiddenData.Metadata) || file.Info is not { } info) return;
            foreach (var (key,raw) in info)
                // 14.11.6. How the colors overlap says nothing about anybody.
                if (key is not ("Trapped" or "Type") && Said(raw) is { Length:>0 } said)
                {
                    Tell(PdfHiddenData.Metadata,key+": "+said);
                    objects.Plan.Anonymous = true;
                }
        }

        // 12.6. What is left of an action and of those that follow it.
        object? Actions(object? raw,bool alone) => objects.Actions(raw,(action,change) =>
        {
            Charge();
            return Leaves(objects,action,change,alone,which,said => Tell(PdfHiddenData.Scripts,said));
        });

        /// <summary>Whether an action goes, because it runs a script or leads out of the document.</summary>
        /// <param name="alone">Whether it happens without anybody who clicks.</param>
        /// <param name="tell">Is told what it does.</param>
        internal bool Leaves(PdfFile.PlannedObjects objects,Dict action,Dict change,bool alone,PdfHiddenData which,Action<string>? tell)
        {
            bool scripts = (which & PdfHiddenData.Scripts) != 0;
            string kind = objects.Name(action.Get("S"));
            switch (kind)
            {
                case "JavaScript" when scripts:
                    tell?.Invoke(HiddenFindings.Beginning(Said(action.Get("JS"))));
                    return true;
                case "Rendition" when scripts && action.Get("JS") is { } script:
                    tell?.Invoke(HiddenFindings.Beginning(Said(script)));
                    // 12.6.4.14. Without a script it has to say what is done.
                    if (action.Get("OP") == null) return true;
                    change["JS"] = null;
                    return false;
                case "URI" when scripts && Said(action.Get("URI")).Trim() is var address && (alone || address.StartsWith("javascript:",StringComparison.OrdinalIgnoreCase)):
                    tell?.Invoke("URI: "+HiddenFindings.Beginning(address));
                    return true;
                case "Launch" or "GoToR" or "GoToE" or "ImportData" or "SubmitForm" when scripts && alone:
                case "Thread" when scripts && alone && action.Get("F") != null:
                    tell?.Invoke(kind+": "+FileName(action.Get("F") ?? action.Get("Win")));
                    return true;
                // 12.6.4.4. A file inside this one.
                case "GoToE" when (which & PdfHiddenData.Attachments) != 0 && action.Get("F") == null: return true;
                case "SetOCGState" when layers.Count != 0:
                    var states = objects.Array(action.Get("State"));
                    var rest = states.Where(s => s is not Reference r || !layers.Contains(objects.Final(r))).ToArray();
                    if (rest.Length == states.Length) return false;
                    if (!rest.Any(s => s is Reference)) return true;
                    change["State"] = rest;
                    return false;
                default: return false;
            }
        }

        // 7.7.4. What the document knows by name.
        object? Trees(object? raw)
        {
            if (objects.Dictionary(raw) is not { Stream:null } names) return raw;
            var rest = ObjectPlan.Copy(names);
            if (Wants(PdfHiddenData.Scripts) && rest.Remove("JavaScript"))
                foreach (var (name,action) in Pairs("JavaScript")) Tell(PdfHiddenData.Scripts,file.Text(name)+": "+HiddenFindings.Beginning(Said(objects.Dictionary(action)?.Get("JS"))));
            if (Wants(PdfHiddenData.Attachments) && rest.Remove("EmbeddedFiles"))
                foreach (var (name,spec) in Pairs("EmbeddedFiles")) Tell(PdfHiddenData.Attachments,FileName(spec) is { Length:>0 } known ? known : file.Text(name));
            if (Wants(PdfHiddenData.PrivateData))
                foreach (var (key,what) in Private)
                    if (rest.Remove(key) && string.Join(", ",Pairs(key).Take(100).Select(p => file.Text(p.Name))) is var all) Tell(PdfHiddenData.PrivateData,all.Length == 0 || key is "IDS" or "URLS" ? what : what+": "+all);
            return rest.Count == names.Count ? raw : rest.Count == 0 ? null : rest;

            IEnumerable<(byte[] Name,object? Value)> Pairs(string key) => PdfFile.LookupTree<byte[]>.Names(objects,objects.Own(catalog,"Names")!.Value,key).Pairs;
        }

        static readonly (string Key,string What)[] Private = [("Templates","Pages that are not shown"),("Pages","Names of pages"),("IDS","Web capture"),("URLS","Web capture"),
            ("AP","Looks for scripts"),("Renditions","Media for scripts"),("AlternatePresentations","Slide shows")];

        // 12.11. What a reader has to be able to do.
        object? Requirements(object? raw)
        {
            if (!Wants(PdfHiddenData.Scripts)) return raw;
            var items = objects.Resolve(raw) is object?[] several ? several : [raw];
            var rest = items.Where(i => objects.Name(objects.Dictionary(i)?.Get("S")) != "EnableJavaScripts").Select(i =>
            {
                var handlers = objects.Dictionary(i)?.Get("RH");
                if (handlers == null || !(objects.Resolve(handlers) as object?[] ?? [handlers]).Any(h => objects.Name(objects.Dictionary(h)?.Get("S")) == "JS")) return i;
                return ObjectPlan.Copy(objects.Dictionary(i),"RH");
            }).ToArray();
            return rest.Length == 0 ? null : rest.SequenceEqual(items) ? raw : rest;
        }

        // 12.4.3. Who has written an article. Its title says what it is.
        void Articles(object? raw)
        {
            if (!Wants(PdfHiddenData.Metadata)) return;
            foreach (var item in objects.Array(raw))
            {
                Charge();
                if (item is not Reference r || objects.Dictionary(r) is not { Stream:null } thread) continue;
                if (thread.ContainsKey("Metadata"))
                {
                    Tell(PdfHiddenData.Metadata,"XMP metadata");
                    objects.Set(r,"Metadata",null);
                }
                if (objects.Dictionary(thread.Get("I")) is not { Stream:null } info || info.Keys.All(k => k == "Title")) continue;
                foreach (var (key,value) in info)
                    if (key != "Title") Tell(PdfHiddenData.Metadata,"Article: "+key+": "+Said(value));
                objects.Set(r,"I",info.Get("Title") is { } title ? new Dict { ["Title"] = title } : null);
            }
        }

        // 14.7.6.4. What programs that draw plans say about the things in them. A number behind it says how often it has changed.
        object? Attributes(object? raw)
        {
            if (!Wants(PdfHiddenData.Metadata)) return raw;
            if (objects.Resolve(raw) is not object?[] items) return User(raw) ? null : raw;
            var rest = new List<object?>(items.Length);
            bool gone = false;
            foreach (var item in items)
            {
                if (objects.Resolve(item) is double or int && gone) continue;
                gone = User(item);
                if (!gone) rest.Add(item);
            }
            return rest.Count == items.Length ? raw : rest.Count == 0 ? null : rest.ToArray();

            bool User(object? attributes)
            {
                if (objects.Dictionary(attributes) is not { } d || objects.Name(d.Get("O")) != "UserProperties") return false;
                foreach (var one in objects.Array(d.Get("P")))
                    if (objects.Dictionary(one) is { } property) Tell(PdfHiddenData.Metadata,Said(property.Get("N"))+": "+Said(property.Get("V")));
                return true;
            }
        }

        object? Classes(object? raw)
        {
            if (!Wants(PdfHiddenData.Metadata) || objects.Dictionary(raw) is not { Stream:null } classes) return raw;
            Dict? copy = null;
            foreach (var (name,attributes) in classes)
            {
                var next = Attributes(attributes);
                if (PdfFile.PlannedObjects.Same(next,attributes)) continue;
                // Elements still name the class.
                (copy ??= ObjectPlan.Copy(classes))[name] = next ?? System.Array.Empty<object?>();
            }
            return copy ?? raw;
        }

        // 7.8.3. The resources of one kind. Names nothing uses go.
        object? Names(string category,object? raw,int depth)
        {
            if (objects.Dictionary(raw) is not { Stream:null } names) return raw;
            var role = category switch { "XObject" => Role.Drawings, "Properties" => Role.Lists, _ => Role.Map };
            var idle = Idle(category,names);
            if (raw is Reference r)
            {
                r = objects.Final(r);
                if (idle.Count == names.Count && idle.Count != 0 && !visited.ContainsKey(r)) return null;
                if (!visited.TryAdd(r,role)) return raw;
                foreach (string name in idle) objects.Set(r,name,null);
                Visit(r,role);
                return raw;
            }
            var rest = idle.Count == 0 ? names : ObjectPlan.Copy(names,[..idle]);
            return rest.Count == 0 && names.Count != 0 ? null : Settled(rest,role,depth+1);
        }

        List<string> Idle(string category,Dict names)
        {
            if (this.idle.TryGetValue(names,out var known)) return known;
            var idle = this.idle[names] = [];
            if (use == null || !use.Names.TryGetValue(names,out var used) || used == null) return idle;
            var lost = unnamed.GetValueOrDefault(names);
            var told = new List<string>();
            foreach (string name in names.Keys)
            {
                // 8.6.5.6. Nothing names these where they matter.
                if (used.Contains(name) || category == "ColorSpace" && name.StartsWith("Default",StringComparison.Ordinal)) continue;
                bool ours = lost?.Contains(name) == true;
                if (!ours && !Wants(PdfHiddenData.Leftovers)) continue;
                idle.Add(name);
                if (!ours) told.Add(name);
            }
            if (told.Count != 0) Tell(PdfHiddenData.Leftovers,"Resources that nothing uses: "+string.Join(", ",told));
            return idle;
        }

        // Remarks in the data of a picture.
        void Picture(Reference r,Dict image)
        {
            if (!Wants(PdfHiddenData.Metadata) || image.Stream == null || image.ExplicitCryptFilter != null || image.ContainsKey("F") || objects.Name(image.Get("Subtype")) != "Image") return;
            var filters = objects.Resolve(image.Get("Filter")) as object?[] ?? [image.Get("Filter")];
            string codec = filters.Length == 0 ? "" : objects.Name(filters[^1]);
            if (codec is not ("DCTDecode" or "DCT" or "JPXDecode")) return;
            byte[] data;
            try { data = file.DecodeImage(image); }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { return; }
            if (PictureRemarks.Without(data,codec == "JPXDecode",said => Tell(PdfHiddenData.Metadata,said)) is not { } rest) return;
            var parameters = objects.Resolve(image.Get("DecodeParms"));
            objects.Refill(r,rest,codec == "JPXDecode" ? codec : "DCTDecode",parameters is object?[] several ? several.ElementAtOrDefault(filters.Length-1) : parameters);
        }

        // 8.11.4. The settings of the layers, without those that go.
        void Layers()
        {
            if (objects.Dictionary(objects.Dictionary(catalog)!.Get("OCProperties")) is not { Stream:null } properties) return;
            if (Wants(PdfHiddenData.Metadata))
            {
                foreach (var layer in document.layerObjects)
                    if (layer.Number != null && file.ReferenceTo(layer) is var id && objects.Dictionary(id) is { } own && !layers.Contains(id) &&
                        objects.Dictionary(own.Get("Usage")) is { Stream:null } usage && usage.Get("CreatorInfo") is { } info)
                    {
                        Tell(PdfHiddenData.Metadata,"Layers: "+Said(info));
                        objects.Set(id,"Usage",ObjectPlan.Copy(usage,"CreatorInfo") is { Count:>0 } rest ? rest : null);
                    }
            }
            var next = ObjectPlan.Copy(properties);
            if (Listed(properties.Get("OCGs"),nested:false) is not object?[] { Length:>0 } groups)
            {
                if (layers.Count == 0) return;
                objects.Set(catalog,"OCProperties",null);
                if (objects.Name(objects.Dictionary(catalog)!.Get("PageMode")) == "UseOC") objects.Set(catalog,"PageMode",null);
                return;
            }
            next["OCGs"] = groups;
            next["D"] = Settings(properties.Get("D"));
            if (properties.Get("Configs") is { } others) next["Configs"] = objects.Array(others).Select(Settings).ToArray();
            if (layers.Count != 0 || changed) objects.Set(catalog,"OCProperties",next);
        }

        bool changed;

        object? Settings(object? raw)
        {
            if (objects.Dictionary(raw) is not { Stream:null } config) return raw;
            var next = ObjectPlan.Copy(config);
            if (Wants(PdfHiddenData.Metadata) && next.Get("Creator") is { } creator)
            {
                Tell(PdfHiddenData.Metadata,"Layers: Creator: "+Said(creator));
                next.Remove("Creator");
                changed = true;
            }
            if (layers.Count == 0) return next;
            foreach (string key in new[] { "ON","OFF","Locked","Order","RBGroups" })
                if (next.Get(key) is { } list)
                    if (Listed(list,nested:key is "Order" or "RBGroups") is object?[] { Length:>0 } rest) next[key] = rest;
                    else next.Remove(key);
            if (next.Get("AS") is { } rules)
            {
                var kept = objects.Array(rules).Select(rule =>
                {
                    if (objects.Dictionary(rule) is not { Stream:null } d) return rule;
                    if (Listed(d.Get("OCGs"),nested:false) is not object?[] { Length:>0 } groups) return null;
                    var copy = ObjectPlan.Copy(d);
                    copy["OCGs"] = groups;
                    return copy;
                }).Where(rule => rule != null).ToArray();
                if (kept.Length == 0) next.Remove("AS");
                else next["AS"] = kept;
            }
            return next;
        }

        // A list of layers without those that go. In a list with levels those below one of them take its place.
        object?[] Listed(object? raw,bool nested,int depth = 0)
        {
            var rest = new List<object?>();
            bool lost = false;
            foreach (var item in objects.Array(raw))
            {
                Charge();
                if (item is Reference r && layers.Contains(objects.Final(r)))
                {
                    lost = true;
                    continue;
                }
                if (nested && depth < 48 && objects.Resolve(item) is object?[] below)
                {
                    var inner = Listed(below,true,depth+1);
                    // A name alone is no group.
                    bool any = inner.Any(i => objects.Resolve(i) is Dict or object?[]);
                    if (lost && any && objects.Resolve(inner[0]) is not byte[]) rest.AddRange(inner);
                    else if (any) rest.Add(inner);
                }
                else rest.Add(item);
                lost = false;
            }
            return rest.ToArray();
        }
    }
}
