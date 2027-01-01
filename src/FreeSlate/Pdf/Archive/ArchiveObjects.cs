using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>6.8 of ISO 19005-2. The attached files that are no PDF/A files of the parts 1 or 2 themselves, which only PDF/A-3 can hold.</summary>
    internal List<int> OtherFiles(CancellationToken token)
    {
        var result = new List<int>();
        foreach (var attachment in Attachments)
        {
            token.ThrowIfCancellationRequested();
            bool fits = false;
            try
            {
                using var inner = Open(new MemoryStream(ReadAttachment(attachment.Index)));
                fits = inner.XmpValue(PdfFile.ArchiveSchema,"part") is "1" or "2";
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or UnauthorizedAccessException) { }
            if (!fits) result.Add(attachment.Index);
        }
        return result;
    }

    /// <summary>Everything of a document that is no content of its pages, as an archive can have it: actions, scripts, fields, layers and attached files.</summary>
    internal void BuildArchiveObjects(ObjectPlan plan,int part,ArchiveNotes notes,CancellationToken token) => new ArchiveObjects(this,new(file,plan),part,notes,token).Run();

    sealed class ArchiveObjects(PdfDocument document,PdfFile.PlannedObjects objects,int part,ArchiveNotes notes,CancellationToken token)
    {
        readonly PdfFile file = document.file;
        readonly Reference catalog = document.file.ReferenceTo(document.file.Catalog);
        readonly HashSet<Dict> files = new(ReferenceEqualityComparer.Instance), associated = new(ReferenceEqualityComparer.Instance);
        readonly List<Reference> loose = [];
        int remaining = 20_000_000;

        Dict Catalog => objects.Dictionary(catalog)!;

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF object graph limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        internal void Run()
        {
            Top();
            Form();
            Pages();
            Bookmarks();
            Layers();
            Everything();
            // 6.8 of ISO 19005-3. Every file belongs to something, at least to the document.
            if (part == 3 && loose.Count != 0) objects.Set(catalog,"AF",objects.Array(Catalog.Get("AF")).Concat(loose.Cast<object?>()).ToArray());
        }

        void Drop(Reference owner,string key,PdfArchiveTopic topic,int? page,string? said)
        {
            if (objects.Dictionary(owner)?.ContainsKey(key) != true) return;
            objects.Set(owner,key,null);
            if (said != null) notes.Changed(topic,page,said);
        }

        // 6.1.12, 6.4.2, 6.5, 6.10 and 6.11 of ISO 19005-2.
        void Top()
        {
            Drop(catalog,"AA",PdfArchiveTopic.Script,null,"Scripts that ran when the document was printed, saved or closed are left out.");
            Drop(catalog,"Requirements",PdfArchiveTopic.Content,null,"What a reader had to be able to do is not said any more.");
            Drop(catalog,"NeedsRendering",PdfArchiveTopic.Field,null,null);
            Drop(catalog,"Perms",PdfArchiveTopic.Protection,null,"The rights that the document gave to some programs are left out.");
            if (Catalog.Get("OpenAction") is { } first && objects.Resolve(first) is Dict && Actions(first,null) is var rest && !PdfFile.PlannedObjects.Same(rest,first)) objects.Set(catalog,"OpenAction",rest);
            if (objects.Dictionary(Catalog.Get("Names")) is not { Stream:null } names) return;
            var own = objects.Own(catalog,"Names")!.Value;
            foreach (var (key,topic,said) in new[] { ("JavaScript",PdfArchiveTopic.Script,"The scripts of the document are left out."),
                ("AlternatePresentations",PdfArchiveTopic.Content,"Slide shows made of parts of the document are left out."), ("Renditions",PdfArchiveTopic.Content,"Films and sounds for scripts are left out."),
                ("Templates",PdfArchiveTopic.Page,"Pages that are not shown are left out."), ("Pages",PdfArchiveTopic.Page,null), ("AP",PdfArchiveTopic.Content,"Pictures for scripts are left out.") })
                if (names.ContainsKey(key)) Drop(own,key,topic,null,said);
            if (objects.Dictionary(own)!.Count == 0) objects.Set(catalog,"Names",null);
        }

        // 6.5.1 and 6.5.2. Actions that only look at the document or at another one stay.
        object? Actions(object? raw,int? page) => objects.Actions(raw,(action,_) =>
        {
            Charge();
            string kind = objects.Name(action.Get("S"));
            if (kind is "GoTo" or "GoToR" or "GoToE" or "Thread" or "URI" or "SubmitForm" || kind == "Named" && objects.Name(action.Get("N")) is "NextPage" or "PrevPage" or "FirstPage" or "LastPage") return false;
            notes.Changed(kind == "JavaScript" ? PdfArchiveTopic.Script : PdfArchiveTopic.Action,page,kind switch
            {
                "JavaScript" => "A script is left out: "+HiddenFindings.Beginning(objects.Dictionary(action.Get("JS")) is { Stream:not null } stream ? file.Text(file.Decode(stream)) : file.Text(objects.Resolve(action.Get("JS")))),
                "Launch" => "A link that started a program or opened a file is left out.",
                "Named" => $"A link to the command {objects.Name(action.Get("N"))} of a program is left out.",
                "ResetForm" => "A button that emptied the form is left out.", "ImportData" => "A button that filled in the form from a file is left out.",
                "Hide" => "An action that showed or hid fields is left out.", "SetOCGState" => "An action that showed or hid layers is left out.",
                _ => "An action that an archive cannot have is left out: "+kind
            });
            return true;
        });

        void Settle(Reference owner,string key,int? page)
        {
            if (objects.Dictionary(owner)?.Get(key) is { } action && Actions(action,page) is var rest && !PdfFile.PlannedObjects.Same(rest,action)) objects.Set(owner,key,rest);
        }

        // 6.4.1. Neither the fields nor their boxes do anything.
        void Form()
        {
            if (objects.Dictionary(Catalog.Get("AcroForm")) is not { Stream:null }) return;
            var form = objects.Own(catalog,"AcroForm")!.Value;
            Drop(form,"NeedAppearances",PdfArchiveTopic.Field,null,null);
            Drop(form,"XFA",PdfArchiveTopic.Field,null,"The description of the form for other programs (XFA) is left out.");
            Drop(form,"CO",PdfArchiveTopic.Field,null,null);
            var seen = new HashSet<Reference>();
            var pending = new Stack<object?>(objects.Array(objects.Dictionary(form)!.Get("Fields")));
            while (pending.TryPop(out var raw))
            {
                Charge();
                if (raw is not Reference r || objects.Dictionary(r) is not { Stream:null } field || !seen.Add(objects.Final(r))) continue;
                Still(r,null);
                foreach (var kid in objects.Array(field.Get("Kids"))) pending.Push(kid);
            }
        }

        void Still(Reference field,int? page)
        {
            foreach (string key in new[] { "A","AA" })
            {
                if (objects.Dictionary(field)?.Get(key) is not { } action) continue;
                foreach (var one in key == "A" ? [action] : objects.Dictionary(action)?.Values.ToArray() ?? [])
                    // Actions that could stay elsewhere have to go as well.
                    if (Actions(one,page) is { } rest && objects.Dictionary(rest) is { } link) notes.Changed(PdfArchiveTopic.Action,page,
                        "A button is no link any more"+(objects.Resolve(link.Get("URI")) is byte[] address ? ": "+HiddenFindings.Beginning(file.Text(address)) : "."));
                objects.Set(field,key,null);
            }
        }

        void Pages()
        {
            for (int number = 1; number <= document.PageCount; number++)
            {
                Charge();
                var page = file.ReferenceTo(document.Page(number).Page);
                Drop(page,"AA",PdfArchiveTopic.Script,number,"What happened when the page was opened or closed is left out.");
                Drop(page,"PresSteps",PdfArchiveTopic.Content,number,"The steps in which a slide show built up the page are left out.");
                Drop(page,"OutputIntents",PdfArchiveTopic.Color,number,null);
                Drop(page,"TemplateInstantiated",PdfArchiveTopic.Page,number,null);
                foreach (var raw in objects.Array(objects.Dictionary(page)!.Get("Annots")))
                {
                    Charge();
                    if (raw is not Reference own || objects.Dictionary(own) is not { Stream:null } note) continue;
                    if (objects.Name(note.Get("Subtype")) == "Widget")
                    {
                        Still(own,number);
                        continue;
                    }
                    Settle(own,"A",number);
                    Settle(own,"PA",number);
                    if (note.Get("AA") is { } events && objects.Events(events,(_,action) => Actions(action,number)) is var rest && !PdfFile.PlannedObjects.Same(rest,events)) objects.Set(own,"AA",rest);
                }
                // 6.1.13. What is larger than the largest page that readers have to know.
                if (Large(document.Page(number))) notes.Problem(PdfArchiveTopic.Page,number,"The page is larger or smaller than an archive can have it.");
            }
        }

        bool Large(PdfPage page)
        {
            foreach (var box in new[] { page.MediaBox,page.CropBox,file.Rectangle(page.Page.Get("BleedBox")),file.Rectangle(page.Page.Get("TrimBox")),file.Rectangle(page.Page.Get("ArtBox")) })
                if (box is [var x,var y,var r,var t] && (r-x is < 3 or > 14400 || t-y is < 3 or > 14400)) return true;
            return false;
        }

        void Bookmarks()
        {
            var seen = new HashSet<Reference>();
            var pending = new Stack<object?>([objects.Dictionary(Catalog.Get("Outlines"))?.Get("First")]);
            while (pending.TryPop(out var raw))
            {
                Charge();
                if (raw is not Reference r || objects.Dictionary(r) is not { Stream:null } item || !seen.Add(objects.Final(r))) continue;
                Settle(r,"A",null);
                pending.Push(item.Get("Next"));
                pending.Push(item.Get("First"));
            }
        }

        // 6.9. Every choice of layers has a name of its own, lists all of them and does nothing by itself.
        void Layers()
        {
            if (objects.Dictionary(Catalog.Get("OCProperties")) is not { Stream:null }) return;
            var own = objects.Own(catalog,"OCProperties")!.Value;
            var groups = objects.Array(objects.Dictionary(own)!.Get("OCGs")).OfType<Reference>().Select(objects.Final).Distinct().ToArray();
            var names = new HashSet<string>();
            var configurations = new List<Reference>();
            if (objects.Own(own,"D",create:true) is { } first) configurations.Add(first);
            if (objects.Dictionary(own)!.Get("Configs") is { } others)
            {
                var all = objects.Array(others).Select(c => c is Reference ? c : objects.Dictionary(c) is { Stream:null } d ? objects.Add(ObjectPlan.Copy(d)) : null).OfType<Reference>().ToArray();
                objects.Set(own,"Configs",all.Length == 0 ? null : all.Cast<object?>().ToArray());
                configurations.AddRange(all);
            }
            foreach (var r in configurations)
            {
                if (objects.Dictionary(r) is not { Stream:null } choice) continue;
                if (choice.Get("AS") is { } usage)
                {
                    Shown(r,choice,usage,groups);
                    objects.Set(r,"AS",null);
                    notes.Changed(PdfArchiveTopic.Layer,null,"Layers do not change any more when the document is printed or enlarged.");
                }
                string name = objects.Resolve(choice.Get("Name")) is byte[] said ? file.Text(said).Trim() : "", stem = name.Length == 0 ? "Layers" : name;
                for (int i = 2; !names.Add(name = name.Length == 0 ? stem : name); i++) name = $"{stem} {i}";
                if (file.Text(objects.Resolve(choice.Get("Name"))) != name) objects.Set(r,"Name",PdfFile.TextBytes(name));
                if (choice.Get("Order") is not { } order) continue;
                var listed = new HashSet<Reference>();
                List(order,listed,0);
                var missing = groups.Where(g => !listed.Contains(g)).Cast<object?>().ToArray();
                if (missing.Length != 0) objects.Set(r,"Order",objects.Array(order).Concat(missing).ToArray());
            }
        }

        void List(object? raw,HashSet<Reference> listed,int depth)
        {
            Charge();
            if (depth > 48) throw new InvalidDataException("PDF nesting limit.");
            foreach (var item in objects.Array(raw))
                if (objects.Resolve(item) is object?[]) List(item,listed,depth+1);
                else if (item is Reference r) listed.Add(objects.Final(r));
        }

        // 8.11.4.4. What the screen shows now stays as it is.
        void Shown(Reference choice,Dict d,object usage,Reference[] groups)
        {
            var (on,off) = (new HashSet<Reference>(),new HashSet<Reference>());
            foreach (var raw in objects.Array(usage))
            {
                if (objects.Dictionary(raw) is not { Stream:null } rule || objects.Name(rule.Get("Event")) != "View" || !objects.Array(rule.Get("Category")).Any(c => objects.Name(c) == "View")) continue;
                foreach (var r in objects.Array(rule.Get("OCGs")).OfType<Reference>().Select(objects.Final))
                {
                    string state = objects.Name(objects.Dictionary(objects.Dictionary(objects.Dictionary(r)?.Get("Usage"))?.Get("View"))?.Get("ViewState"));
                    if (state == "ON") on.Add(r);
                    else if (state == "OFF") off.Add(r);
                }
            }
            if (on.Count+off.Count == 0) return;
            foreach (var (key,more,less) in new[] { ("ON",on,off),("OFF",off,on) })
                objects.Set(choice,key,objects.Array(d.Get(key)).OfType<Reference>().Select(objects.Final).Where(r => !less.Contains(r)).Union(more.Intersect(groups)).Cast<object?>().ToArray());
        }

        // 6.1.7, 6.6.2.1, 6.8 and 6.1.13. What holds for every object, wherever it stands.
        void Everything()
        {
            foreach (string key in new[] { "AF" }) Associated(Catalog.Get(key));
            var seen = new HashSet<Reference> { catalog };
            var pending = new Queue<Reference>([catalog]);
            while (pending.TryDequeue(out var r))
            {
                var value = objects.Resolve(r);
                if (value is Dict d) Object(r,d);
                Follow(objects.Resolve(r),0);
            }
            if (file.Info is { Number:not null } info) Follow(info,0);
            foreach (var spec in files.Where(f => !associated.Contains(f))) loose.Add(file.ReferenceTo(spec));

            void Follow(object? raw,int depth)
            {
                Charge();
                if (depth > 80) throw new InvalidDataException("PDF nesting limit.");
                switch (raw)
                {
                    case Reference next:
                        next = objects.Final(next);
                        if (seen.Add(next)) pending.Enqueue(next);
                        break;
                    case byte[] { Length:>32767 }: notes.Problem(PdfArchiveTopic.Content,null,"A text is longer than an archive can have it."); break;
                    case object?[] items:
                        foreach (var item in items) Follow(item,depth+1);
                        break;
                    case Dict inner:
                        foreach (var (key,item) in inner)
                            if (key != "Length" || inner.Stream == null) Follow(item,depth+1);
                        break;
                }
            }
        }

        void Associated(object? raw)
        {
            foreach (var one in objects.Resolve(raw) is object?[] several ? several : raw == null ? [] : [raw])
                if (objects.Dictionary(one) is { } spec) associated.Add(spec);
        }

        void Object(Reference r,Dict d)
        {
            if (d.Stream != null && d.Get("F") != null)
            {
                // The bytes stand in another file, which nobody has.
                notes.Problem(PdfArchiveTopic.Content,null,"A part of the content is in another file.");
            }
            if (d.Get("AF") is { } own) Associated(own);
            // 6.6.2.3. What programs have noted down about single parts would have to be described as well.
            if (r != catalog && d.ContainsKey("Metadata") && objects.Dictionary(d.Get("Metadata")) is { Stream:not null })
            {
                objects.Set(r,"Metadata",null);
                notes.Changed(PdfArchiveTopic.Metadata,null,"Properties that only belong to a picture or to another part of the document are left out.");
            }
            if (d.Stream == null && objects.Dictionary(d.Get("EF")) is { Stream:null } embedded) File(r,d,embedded);
        }

        void File(Reference r,Dict spec,Dict embedded)
        {
            if (!files.Add(spec)) return;
            var name = objects.Resolve(spec.Get("UF")) as byte[] ?? objects.Resolve(spec.Get("F")) as byte[] ?? [];
            foreach (string key in new[] { "F","UF" })
                if (objects.Resolve(spec.Get(key)) is not byte[] { Length:>0 }) objects.Set(r,key,name.Length == 0 ? PdfFile.TextBytes("file") : name);
            var stream = embedded.Get("UF") ?? embedded.Get("F") ?? embedded.Values.FirstOrDefault(v => objects.Dictionary(v)?.Stream != null);
            if (embedded.Keys.Any(k => k is not ("F" or "UF")) && stream != null) objects.Set(r,"EF",new Dict { ["F"] = stream,["UF"] = stream });
            if (part != 3) return;
            if (objects.Name(spec.Get("AFRelationship")).Length == 0) objects.Set(r,"AFRelationship","Unspecified");
            if (stream is not Reference data || objects.Dictionary(data) is not { Stream:not null } content) return;
            if (objects.Name(content.Get("Subtype")) is var kind && !kind.Contains('/')) objects.Set(data,"Subtype","application/octet-stream");
            if (objects.Resolve(objects.Dictionary(content.Get("Params"))?.Get("ModDate")) is not byte[])
            {
                var known = ObjectPlan.Copy(objects.Dictionary(content.Get("Params")));
                known["ModDate"] = known.Get("CreationDate") ?? InfoStamp(DateTime.UtcNow);
                objects.Set(data,"Params",known);
            }
        }
    }
}
