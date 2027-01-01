using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Which annotations and fields of a document go when hidden data is taken out of it.</summary>
    sealed class HiddenNotes
    {
        readonly PdfDocument document;
        readonly PdfFile file;
        readonly PdfHiddenData which;
        readonly HiddenLayers layers;
        readonly HiddenFindings found;
        // Where they stand in the lists of their pages.
        readonly SortedDictionary<int,HashSet<int>> gone = [];
        // Those that are boxes of fields, and the fields that have none.
        readonly HashSet<Reference> boxes = [];

        internal HiddenNotes(PdfDocument document,PdfHiddenData which,HiddenLayers layers,HiddenFindings found)
        {
            (this.document,this.which,this.layers,this.found) = (document,which,layers,found);
            file = document.file;
        }

        bool Wants(PdfHiddenData kind) => (which & kind) != 0;

        /// <summary>Marks that say what is to be blacked out. Without them nobody would know that this has not been done.</summary>
        internal bool Pending { get; private set; }

        internal void Look(CancellationToken token)
        {
            var links = new PdfFile.PlannedObjects(file,file.CreatePlan());
            var objects = new HiddenObjects(document,links,which,null,new Dictionary<Dict,HashSet<string>>(),[],found,token);
            var shown = new HashSet<Reference>();
            for (int number = 1; number <= document.PageCount; number++)
            {
                token.ThrowIfCancellationRequested();
                var page = document.Page(number);
                var items = file.Array(page.Page.Get("Annots"));
                if (items.Length == 0) continue;
                var several = new HashSet<int>();
                for (int i = 0; i < items.Length; i++)
                {
                    if (file.Dictionary(items[i]) is not { Stream:null } note) continue;
                    if (items[i] is Reference r) shown.Add(links.Final(r));
                    var why = Why(note,number,i,page);
                    if (why == PdfHiddenData.None) continue;
                    several.Add(i);
                    string kind = file.Name(note.Get("Subtype"));
                    if (kind == "Redact") Pending = true;
                    if (kind == "Widget" && items[i] is Reference box) boxes.Add(links.Final(box));
                    if (why == PdfHiddenData.HiddenLayers) found.Reach(why,number,layers.Name(new(file.Dictionary(note.Get("OC"))!,null)),Place(note,page) ?? ContentTrace.Nothing);
                    else if (kind != "Popup" && why != PdfHiddenData.Scripts) found.Add(why,number,Text(note,kind),Area(note,page));
                }
                if (several.Count == 0) continue;
                // What belongs to a comment goes with it.
                foreach (int i in gone[number] = new AnnotationStep(document,file.CreatePlan(),token).Related(number,several,locked:true))
                    if (!several.Contains(i) && file.Dictionary(items[i]) is { } other && file.Name(other.Get("Subtype")) is not "Popup" and var kind) found.Add(PdfHiddenData.Comments,number,Text(other,kind),Area(other,page));
            }
            if (!Wants(PdfHiddenData.HiddenFields)) return;
            var form = new PdfFile.FormEditor(links,file.ReferenceTo(file.Catalog));
            foreach (var node in form.Load(out _))
                if (node.Kids.Count == 0 && node.Id is { } id && !shown.Contains(id) && links.Resolve(form.Inherited(node,"FT")) != null && boxes.Add(id))
                    found.Add(PdfHiddenData.HiddenFields,null,Text(node.Values!,"Widget"));

            PdfHiddenData Why(Dict note,int number,int index,PdfPage page)
            {
                string kind = file.Name(note.Get("Subtype"));
                bool field = kind == "Widget";
                var box = file.Rectangle(note.Get("Rect"));
                bool empty = box is not [var x,var y,var r,var t] || r-x < .01 && t-y < .01;
                bool outside = !empty && Place(note,page) is var (left,top,right,bottom) && (right <= 0 || bottom <= 0 || left >= page.Width || top >= page.Height);
                if (layers.Fates != null) return file.Dictionary(note.Get("OC")) is { } own && !layers.Seen(own) ? PdfHiddenData.HiddenLayers : PdfHiddenData.None;
                if (field)
                    return Wants(PdfHiddenData.HiddenFields) && (empty || outside || Unseen(note,number,index)) ? PdfHiddenData.HiddenFields : PdfHiddenData.None;
                if (Wants(PdfHiddenData.Attachments) && kind == "FileAttachment") return PdfHiddenData.Attachments;
                if (Wants(PdfHiddenData.Comments) && (kind == "Popup" || PdfFile.IsMarkup(kind))) return PdfHiddenData.Comments;
                if (Wants(PdfHiddenData.HiddenLayers) && file.Dictionary(note.Get("OC")) is { } layer && !layers.Seen(layer)) return PdfHiddenData.HiddenLayers;
                if (Wants(PdfHiddenData.CroppedContent) && outside && kind != "Popup") return PdfHiddenData.CroppedContent;
                // A link that only runs a script does nothing afterwards.
                return Wants(PdfHiddenData.Scripts) && kind == "Link" && note.Get("Dest") == null && note.Get("A") is { } action &&
                    links.Actions(action,(d,change) => objects.Leaves(links,d,change,false,which & PdfHiddenData.Scripts,said => found.Add(PdfHiddenData.Scripts,number,said))) == null ? PdfHiddenData.Scripts : PdfHiddenData.None;
            }

            // 12.5.3. Neither on the screen nor on paper.
            bool Unseen(Dict note,int number,int index)
            {
                int flags = file.DisplayFlags(note,number,index);
                var (shown,printed) = file.Dictionary(note.Get("OC")) is { } layer ? layers.Views(new(layer,null)) : (true,true);
                return (flags & 2) != 0 || !(shown && (flags & 32) == 0) && !(printed && (flags & 4) != 0);
            }
        }

        // What it says, or what it is.
        string Text(Dict note,string kind)
        {
            if (kind == "Widget")
            {
                string value = file.Resolve(file.FieldAttribute(note,"V")) switch
                {
                    byte[] text => file.Text(text), string name => name, object?[] several => string.Join(", ",several.Select(file.Text)),
                    Dict { Stream:not null } => "…", _ => ""
                };
                return file.QualifiedFieldName(note)+(value.Length == 0 ? "" : ": "+value);
            }
            if (kind == "FileAttachment")
            {
                var spec = file.Resolve(note.Get("FS"));
                if (file.Text(spec is Dict d ? d.Get("UF") ?? d.Get("F") : spec) is { Length:>0 } name) return name;
            }
            return file.Text(note.Get("Contents")) is { Length:>0 } said && !string.IsNullOrWhiteSpace(said) ? said : kind;
        }

        (double X,double Y,double R,double T)? Place(Dict note,PdfPage page) =>
            file.Rectangle(note.Get("Rect")) is [var x,var y,var r,var t] ? ContentTrace.Mapped(page.Transform,(x,y,r,t)) : null;

        PdfQuad? Area(Dict note,PdfPage page) => Place(note,page) is var (x,y,r,t) ? PdfQuad.Of(new(x,y,r-x,t-y)) : null;

        /// <summary>Take them out, with everything that refers to them.</summary>
        internal void Remove(ObjectPlan plan,CancellationToken token)
        {
            if (gone.Count == 0 && boxes.Count == 0) return;
            var step = new AnnotationStep(document,plan,token);
            foreach (var (number,indices) in gone) step.Take(number,indices);
            if (boxes.Count != 0) step.FinishControls(boxes);
            else step.Finish();
        }

        /// <summary>Leave them out for a look at the rest, whatever the document allows.</summary>
        internal void Omit(PdfFile.PlannedObjects objects)
        {
            foreach (var (number,indices) in gone)
            {
                var page = document.Page(number).Page;
                var items = file.Array(page.Get("Annots"));
                objects.Set(file.ReferenceTo(page),"Annots",items.Where((_,i) => !indices.Contains(i)).ToArray());
            }
            if (boxes.Count != 0) new PdfFile.FormEditor(objects,file.ReferenceTo(file.Catalog)).RemoveWidgets(boxes);
        }
    }

    internal void RequireOwnPages()
    {
        if (pages.Exists(p => p.Xfa != null)) throw new NotSupportedException("The pages of an XFA form come from its template and are not in the file.");
    }

    /// <summary>What the document holds and its pages do not show.</summary>
    /// <param name="plan">Gets everything that has to change for this to be gone. Nothing if there is nothing of the kind.</param>
    /// <param name="remove">Whether it is to be carried out. Otherwise the rights to the document do not matter.</param>
    /// <param name="past">How many earlier versions the file has, and how many objects that nothing leads to.</param>
    /// <param name="settled">Layers that are decided, and whether they are shown from now on. They go, and nothing else counts as hidden.</param>
    internal IReadOnlyList<PdfHiddenItem> BuildHiddenData(ObjectPlan plan,PdfHiddenData which,bool remove,(int Versions,int Objects) past,CancellationToken token,IReadOnlyDictionary<int,bool>? settled = null)
    {
        bool Wants(PdfHiddenData kind) => (which & kind) != 0;
        var found = new HiddenFindings();
        var layers = new HiddenLayers(this,settled == null ? null : Fates(settled));
        var catalog = file.ReferenceTo(file.Catalog);
        if (Wants(PdfHiddenData.Leftovers))
        {
            for (int i = 1; i <= past.Versions; i++) found.Add(PdfHiddenData.Leftovers,null,$"Earlier version {i} of {past.Versions}");
            if (past.Objects != 0) found.Add(PdfHiddenData.Leftovers,null,past.Objects == 1 ? "1 object that nothing uses" : past.Objects+" objects that nothing uses");
            // They are gone once the file has been written anew.
            plan.Anew = past != default;
        }

        var notes = new HiddenNotes(this,which,layers,found);
        notes.Look(token);
        if (remove)
        {
            if (notes.Pending) throw new InvalidOperationException("The document has marks for content that is to be blacked out. Apply them first, or delete them.");
            notes.Remove(plan,token);
        }
        else notes.Omit(new(file,plan));

        var objects = new PdfFile.PlannedObjects(file,plan);
        Dictionary<Dict,HashSet<string>> unnamed = new(ReferenceEqualityComparer.Instance);
        IReadOnlySet<Dict> left = new HashSet<Dict>();
        if (Wants(HiddenContent.Kinds|PdfHiddenData.PrivateData))
        {
            var content = new HiddenContent(this,objects,which,layers,found,token);
            content.Run();
            (unnamed,left) = (content.Unnamed,content.Left);
            if (PdfFile.StructureEditor.Open(objects,catalog) is { } tags)
            {
                content.Settle(tags);
                tags.Write();
            }
        }
        if (layers.Fates != null) SettleLayers(objects,layers.Fates,token);

        ResourceUse? use = null;
        var idle = new HashSet<Reference>();
        if (Wants(PdfHiddenData.Leftovers) || unnamed.Count != 0 || left.Count != 0 || Wants(PdfHiddenData.HiddenLayers) && layerObjects.Count != 0)
        {
            use = Use(objects,token);
            // What stood in a picture or a form that is not drawn any more is tagged as a whole.
            var pictures = left.Where(d => objects.Dictionary(file.ReferenceTo(d))?.Get("StructParent") != null).Select(file.ReferenceTo).Where(r => !use.Drawn.Contains(r)).ToArray();
            if (pictures.Length != 0 && PdfFile.StructureEditor.Open(objects,catalog) is { } tags)
            {
                tags.RemoveAnnotations(pictures);
                tags.Write();
            }
            if (!Wants(PdfHiddenData.Leftovers))
                // Resources that nothing uses stay, with their layers. Those that belong to one nobody sees go with it.
                foreach (var (names,used) in use.Names)
                    foreach (var (name,raw) in names)
                    {
                        if (used?.Contains(name) != false || unnamed.GetValueOrDefault(names)?.Contains(name) == true || objects.Dictionary(raw) is not { } item) continue;
                        var layer = objects.Dictionary(item.Get("OC")) ?? (objects.Name(item.Get("Type")) is "OCG" or "OCMD" ? item : null);
                        if (layer == null) continue;
                        if (!Wants(PdfHiddenData.HiddenLayers) || layers.Seen(layer) && layers.Fates?.Of(layer.Number == null ? layer : file.ReferenceTo(layer)) == null) use.Layer(layer);
                        else
                        {
                            if (!unnamed.TryGetValue(names,out var all)) unnamed[names] = all = new(StringComparer.Ordinal);
                            all.Add(name);
                        }
                    }
            var groups = use.Layers.SelectMany(l => layers.Groups(objects,l)).ToHashSet();
            foreach (var layer in layerObjects)
            {
                if (layer.Number == null || file.ReferenceTo(layer) is var id && groups.Contains(id)) continue;
                bool ours = layers.Told.Contains(layer);
                if (!ours && !Wants(PdfHiddenData.Leftovers)) continue;
                idle.Add(id);
                if (!ours) found.Add(PdfHiddenData.Leftovers,null,"Layer that nothing uses: "+file.Text(layer.Get("Name")));
            }
        }
        new HiddenObjects(this,objects,which,use,unnamed,idle,found,token).Run();
        if (!found.Any && settled == null) plan.Clear();
        return found.Items();
    }

    // What the document draws once the plan has been carried out.
    ResourceUse Use(PdfFile.PlannedObjects objects,CancellationToken token)
    {
        var use = new ResourceUse(file,objects,Reader(pages[0],token),token);
        for (int number = 1; number <= PageCount; number++)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(number);
            var now = page.Page.Number == null ? page.Page : objects.Dictionary(file.ReferenceTo(page.Page))!;
            var resources = objects.Dictionary(now.Get("Resources")) ?? page.Resources;
            var contents = now.Get("Contents");
            if (contents is Reference r && objects.IsNew(r)) use.Follow(file.Decode(objects.Dictionary(r)!),resources);
            else if (Reader(page,token).PageProgram().Program is { } program) use.Follow(contents == null ? [] : program,resources);
            else use.Keep(resources);
            foreach (var item in objects.Array(now.Get("Annots")))
            {
                if (objects.Dictionary(item) is not { Stream:null } note) continue;
                use.Layer(note.Get("OC"));
                if (objects.Dictionary(note.Get("AP")) is { Stream:null } looks)
                    foreach (var look in looks.Values)
                        if (objects.Dictionary(look) is { Stream:null } states) foreach (var state in states.Values) Look(state,resources);
                        else Look(look,resources);
                Look(note.Get("RO"),resources);
                if (objects.Dictionary(note.Get("MK")) is { } icons)
                    foreach (string key in new[] { "I","RI","IX" }) Look(icons.Get(key),resources);
            }
        }
        // 12.7.3. Fields can ask for the fonts of the form at any time, and scripts for looks and pages that have a name.
        use.Keep(objects.Dictionary(objects.Dictionary(file.Catalog.Get("AcroForm"))?.Get("DR")));
        var catalog = file.ReferenceTo(file.Catalog);
        if (objects.Dictionary(file.Catalog.Get("Names")) is { } names)
            foreach (string key in new[] { "AP","Templates" })
                if (names.ContainsKey(key))
                    foreach (var (_,item) in PdfFile.LookupTree<byte[]>.Names(objects,objects.Own(catalog,"Names")!.Value,key).Pairs)
                        if (key == "AP") Look(item,new());
                        else use.Keep(objects.Dictionary(objects.Dictionary(item)?.Get("Resources")));
        return use;

        void Look(object? raw,Dict around)
        {
            if (objects.Dictionary(raw) is not { Stream:not null } look) return;
            use.Follow(raw,around);
            // A field can get another text at any time.
            use.Keep(objects.Dictionary(look.Get("Resources")));
        }
    }
}
