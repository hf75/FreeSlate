using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

// What a document says about itself as a whole: its properties, how it opens, and the files that it carries.
public sealed partial class PdfDocument
{
    /// <summary>What a reader shows or does when it opens the document, or null if the document leaves that to it.
    /// <see cref="PdfEditSession.SetOpening"/> takes it back.</summary>
    public PdfTarget? Opening
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            return file.Resolve(file.Catalog.Get("OpenAction")) switch
            {
                Dict { Stream:null } action => ReadTarget(new() { ["A"] = action }),
                object?[] place => ReadTarget(new() { ["Dest"] = place }),
                _ => null
            };
        }
    }

    internal void BuildOpening(ObjectPlan plan,PdfTarget? target)
    {
        RequireDocumentChange();
        if (SameTarget(target,Opening)) return;
        var (place,action) = WrittenTarget(target);
        new PdfFile.PlannedObjects(file,plan).Set(file.ReferenceTo(file.Catalog),"OpenAction",place ?? action);
    }

    internal void BuildProperties(ObjectPlan plan,PdfMetadataEdit edit)
    {
        RequireDocumentChange();
        if (edit.CreationTime is { } time && time.Ticks%TimeSpan.TicksPerSecond != 0) throw new ArgumentException("PDF creation times must specify whole seconds.",nameof(edit));
        RequireVersion(new(file,plan),"1.4");
        // Nobody can keep what stands in a packet that cannot be read.
        bool renew = false;
        try { if (file.Resolve(file.Catalog.Get("Metadata")) != null) _ = new XmpUpdate(LoadPacket(DocumentPacket,default)); }
        catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException) { renew = true; }
        if (UpdatePacketDates(DateTime.UtcNow,plan,edit,renew:renew) is { } packet) StorePacket(plan,packet);
    }

    // The packet in the stream that has held it so far.
    void StorePacket(ObjectPlan plan,byte[] packet)
    {
        if (file.Dictionary(file.Catalog.Get("Metadata")) is not { Number:not null,Stream:not null } metadata) return;
        var patch = plan.Patch(metadata);
        patch.Stream = packet;
        string? filter = metadata.ExplicitCryptFilter ?? (metadata.ClearMetadata && file.NewMetadataClear ? "Identity" : null);
        patch["Filter"] = filter == null ? null : "Crypt";
        patch["DecodeParms"] = filter == null ? null : new Dict { ["Name"] = filter };
        patch["DL"] = null;
    }

    // 7.7.2 and 12.2. Only what differs is written, and what a reader does anyway is left out.
    internal void BuildViewerPreferences(ObjectPlan plan,PdfViewerPreferences now)
    {
        RequireDocumentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var catalog = file.ReferenceTo(file.Catalog);
        var old = ViewerPreferences;
        Reference? own = null;
        Name("PageMode",old.PageMode,now.PageMode,"UseNone",now.PageMode switch { "UseOC" => "1.5", "UseAttachments" => "1.6", _ => "1.0" },
            "UseNone","UseOutlines","UseThumbs","FullScreen","UseOC","UseAttachments");
        Name("PageLayout",old.PageLayout,now.PageLayout,"SinglePage",now.PageLayout?.StartsWith("TwoPage") == true ? "1.5" : "1.0",
            "SinglePage","OneColumn","TwoColumnLeft","TwoColumnRight","TwoPageLeft","TwoPageRight");
        Flag("HideToolbar",old.HideToolbar,now.HideToolbar);
        Flag("HideMenubar",old.HideMenubar,now.HideMenubar);
        Flag("HideWindowUI",old.HideWindowUI,now.HideWindowUI);
        Flag("FitWindow",old.FitWindow,now.FitWindow);
        Flag("CenterWindow",old.CenterWindow,now.CenterWindow);
        Flag("DisplayDocTitle",old.DisplayDocTitle,now.DisplayDocTitle,"1.4");
        Name("NonFullScreenPageMode",old.NonFullScreenPageMode,now.NonFullScreenPageMode,"UseNone",now.NonFullScreenPageMode == "UseAttachments" ? "2.0" : "1.2",
            "UseNone","UseOutlines","UseThumbs","UseOC","UseAttachments");
        Name("Direction",old.Direction,now.Direction,"L2R","1.3","L2R","R2L");
        foreach (var (key,before,after) in new[] { ("ViewArea",old.ViewArea,now.ViewArea),("ViewClip",old.ViewClip,now.ViewClip),("PrintArea",old.PrintArea,now.PrintArea),("PrintClip",old.PrintClip,now.PrintClip) })
        {
            if (after != before && Version == "2.0") throw new NotSupportedException($"PDF 2.0 has given up {key}.");
            Name(key,before,after,"CropBox","1.4","MediaBox","CropBox","BleedBox","TrimBox","ArtBox");
        }
        Name("PrintScaling",old.PrintScaling,now.PrintScaling,"AppDefault","1.6","AppDefault","None");
        Name("Duplex",old.Duplex ?? "",now.Duplex ?? "","","1.7","","Simplex","DuplexFlipShortEdge","DuplexFlipLongEdge");
        if (now.PickTrayByPDFSize != old.PickTrayByPDFSize) Set("PickTrayByPDFSize",now.PickTrayByPDFSize,"1.7");
        var ranges = now.PrintPageRange ?? throw new ArgumentException("Expected ranges of pages.",nameof(now));
        if (!ranges.SequenceEqual(old.PrintPageRange))
        {
            if (ranges.Any(r => r == null || r.First < 1 || r.First > r.Last || r.Last > PageCount)) throw new ArgumentException("Expected ranges of pages of the document.",nameof(now));
            Set("PrintPageRange",ranges.Count == 0 ? null : ranges.SelectMany(r => new object?[] { (double)r.First,(double)r.Last }).ToArray(),"1.7");
        }
        if (now.NumCopies != old.NumCopies)
        {
            if (now.NumCopies is < 1) throw new ArgumentException("Expected a number of copies.",nameof(now));
            Set("NumCopies",(double?)now.NumCopies,"1.7");
        }
        if (now.EnforcePrintScaling && now.PrintScaling != "None") throw new ArgumentException("There is no print scaling to enforce.",nameof(now));
        if (now.EnforcePrintScaling != old.EnforcePrintScaling) Set("Enforce",now.EnforcePrintScaling ? new object?[] { "PrintScaling" } : null,"2.0");
        if (own is { } rest && objects.Dictionary(rest) is { Count:0 }) objects.Set(catalog,"ViewerPreferences",null);

        void Set(string key,object? value,string version)
        {
            if (version == "2.0" && value != null && Version != "2.0") throw new NotSupportedException($"This value of {key} requires PDF 2.0.");
            if (key is "PageMode" or "PageLayout") objects.Set(catalog,key,value);
            else objects.Set((own ??= objects.Own(catalog,"ViewerPreferences",create:true))!.Value,key,value);
            if (value != null) RequireVersion(objects,version);
        }

        void Name(string key,string before,string? after,string usual,string version,params string[] known)
        {
            if (after == before) return;
            if (!known.Contains(after)) throw new ArgumentException($"Expected {string.Join(", ",known.Where(k => k.Length != 0))} for {key}.",nameof(now));
            Set(key,after == usual ? null : after,version);
        }

        void Flag(string key,bool before,bool after,string version = "1.2")
        {
            if (after != before) Set(key,after ? true : null,version);
        }
    }

    // An encrypted document in an unencrypted one is what this file is there for.
    void RequireAttachments()
    {
        RequireDocumentChange();
        if (Inventory.Entries.Any(e => e.Spec.Get("EP") != null || e.Relationship == "EncryptedPayload")) throw new UnauthorizedAccessException("Cannot modify an encrypted payload wrapper.");
    }

    /// <summary>7.11.4. Files that belong to the document as a whole, and with a relationship also those of 14.13.2.</summary>
    /// <returns>The references of their specifications.</returns>
    internal List<Reference> BuildAttachments(ObjectPlan plan,IReadOnlyList<PdfAttachedFile> files,CancellationToken token)
    {
        RequireAttachments();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var catalog = file.ReferenceTo(file.Catalog);
        var names = PdfFile.LookupTree<byte[]>.Names(objects,objects.Own(catalog,"Names",create:true)!.Value,"EmbeddedFiles");
        var added = new List<Reference>();
        var related = new List<object?>();
        foreach (var one in files)
        {
            token.ThrowIfCancellationRequested();
            if (one?.Data == null) throw new ArgumentException("Expected files with a name and data.",nameof(files));
            // The name alone, whatever folder it comes from.
            string name = one.Name[(one.Name.LastIndexOfAny(['/','\\'])+1)..];
            var spec = AnnotationWriter.AddFile(plan,name,one.Data,one.MediaType ?? MediaTypeOf(name),InfoStamp((one.Modified ?? DateTimeOffset.UtcNow).UtcDateTime),one.Description);
            if (one.Relationship != null)
            {
                CheckNewRelationship(one.Relationship);
                objects.Set(spec,"AFRelationship",one.Relationship);
                related.Add(spec);
            }
            var key = PdfFile.TextBytes(name);
            for (int i = 2; names.Find(key) != null; i++) key = PdfFile.TextBytes(name+" ("+i+")");
            names.Set(key,spec);
            added.Add(spec);
        }
        names.Write();
        if (related.Count != 0) objects.Set(catalog,"AF",objects.Array(objects.Dictionary(catalog)!.Get("AF")).Concat(related).ToArray());
        RequireVersion(objects,"1.7");
        return added;
    }

    static string MediaTypeOf(string name) => Path.GetExtension(name).ToLowerInvariant() switch
    {
        ".txt" => "text/plain", ".csv" => "text/csv", ".html" or ".htm" => "text/html", ".xml" => "text/xml", ".json" => "application/json", ".md" => "text/markdown",
        ".pdf" => "application/pdf", ".zip" => "application/zip", ".rtf" => "application/rtf",
        ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg", ".gif" => "image/gif", ".tif" or ".tiff" => "image/tiff", ".svg" => "image/svg+xml",
        ".mp3" => "audio/mpeg", ".mp4" => "video/mp4",
        ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".pptx" => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".odt" => "application/vnd.oasis.opendocument.text", ".ods" => "application/vnd.oasis.opendocument.spreadsheet", ".odp" => "application/vnd.oasis.opendocument.presentation",
        _ => "application/octet-stream"
    };

    // What an attachment is stored in. One that belongs to another file, or to a film, does not stand for itself.
    FileEntry EntryOf(int attachment)
    {
        var all = Attachments;
        if (attachment < 0 || attachment >= all.Count) throw new ArgumentOutOfRangeException(nameof(attachment),"The document has no such attachment.");
        return Inventory.Entries.FirstOrDefault(e => e.Indices.Contains(attachment)) is { } entry && !all[attachment].MediaOnly ? entry :
            throw new InvalidOperationException("The file is a part of something else.");
    }

    internal void BuildAttachmentText(ObjectPlan plan,int attachment,string? description)
    {
        RequireAttachments();
        var entry = EntryOf(attachment);
        if ((description ?? "") == entry.Description) return;
        if (entry.Spec.Number == null) throw new NotSupportedException("The description of this file cannot be changed.");
        var objects = new PdfFile.PlannedObjects(file,plan);
        objects.Set(file.ReferenceTo(entry.Spec),"Desc",string.IsNullOrEmpty(description) ? null : PdfFile.TextBytes(description));
        RequireVersion(objects,"1.6");
    }

    /// <summary>Take files out of the document. A comment that is there for one of them goes with it.</summary>
    internal void BuildAttachmentRemoval(ObjectPlan plan,IReadOnlyList<int> attachments,CancellationToken token)
    {
        RequireAttachments();
        var gone = attachments.Select(a => EntryOf(a).Spec).ToHashSet(ReferenceEqualityComparer.Instance);
        var objects = new PdfFile.PlannedObjects(file,plan);
        var catalog = file.ReferenceTo(file.Catalog);
        var step = new Lazy<AnnotationStep>(() => new(this,plan,token));
        for (int number = 1; number <= PageCount; number++)
        {
            token.ThrowIfCancellationRequested();
            var notes = file.Array(Page(number).Page.Get("Annots"));
            var carriers = Enumerable.Range(0,notes.Length).Where(i => file.Dictionary(notes[i]) is { } note && file.Name(note.Get("Subtype")) == "FileAttachment" &&
                file.Dictionary(note.Get("FS")) is { } spec && gone.Contains(spec)).ToArray();
            if (carriers.Length == 0) continue;
            RequireComments("Annots.Delete");
            step.Value.Delete(number,carriers,locked:true);
        }
        if (step.IsValueCreated) step.Value.Finish();
        if (objects.Own(catalog,"Names") is { } directory)
        {
            var names = PdfFile.LookupTree<byte[]>.Names(objects,directory,"EmbeddedFiles");
            foreach (var (key,spec,_) in Inventory.Members)
                if (gone.Contains(spec)) names.Set(key,null);
            names.Write();
            if (!names.Pairs.Any())
            {
                if (objects.Name(objects.Dictionary(catalog)!.Get("PageMode")) == "UseAttachments") objects.Set(catalog,"PageMode",null);
                if (objects.Dictionary(catalog)!.ContainsKey("Collection")) objects.Set(catalog,"Collection",null);
            }
            // 12.3.5. The file that a portfolio shows first.
            else if (file.Dictionary(file.Catalog.Get("Collection")) is { } collection && file.Resolve(collection.Get("D")) is byte[] first && names.Find(first) == null &&
                objects.Own(catalog,"Collection") is { } portfolio) objects.Set(portfolio,"D",null);
        }
        // 14.13. Pages, tags and other things can be associated with a file as well.
        var owners = new HashSet<Dict>(ReferenceEqualityComparer.Instance) { file.Catalog };
        if (Inventory.Entries.Any(e => e.Sources.Count != 0 && gone.Contains(e.Spec)))
            foreach (var component in ComponentDictionaries(token)) owners.Add(component.Owner);
        foreach (var owner in owners)
            foreach (string key in new[] { "AF","MCAF" })
            {
                if (owner.Number == null || owner.Get(key) == null) continue;
                var items = file.Array(owner.Get(key));
                var rest = items.Where(i => file.Dictionary(i) is not { } spec || !gone.Contains(spec)).ToArray();
                if (rest.Length != items.Length) objects.Set(file.ReferenceTo(owner),key,rest.Length == 0 ? null : rest);
            }
    }

    /// <summary>Every change that a separate copy can get, as a part of this one.</summary>
    internal void BuildRevision(ObjectPlan plan,PdfRevisionEdit edit,CancellationToken token)
    {
        var utc = DateTime.UtcNow;
        if (Changes(plan,edit,utc,token) is not { } made) return;
        byte[]? packet = made.Metadata != null || edit.Associations != null ? UpdatePacketDates(utc,plan,made.Metadata,made.Version) : null;
        if (edit.Associations is { } associations) BuildAssociationChanges(plan,associations,utc,token,ref packet);
        if (packet != null) StorePacket(plan,packet);
    }

    /// <summary>12.7.8.3. The comments that somebody has made in another copy of the document and sent on their own.</summary>
    internal int BuildFdfComments(ObjectPlan plan,PdfFdfDocument data,CancellationToken token)
    {
        if (data.Annotations.Count == 0) return 0;
        RequireComments("Annots.Create");
        if (ProtectedHistory) throw new NotSupportedException("The comments of a data file cannot be put into a signed document.");
        if (data.Identifiers.Count > 0 && !file.MatchesFdfId(data.Identifiers[0])) throw new InvalidDataException("This FDF names a different PDF identifier.");
        var composer = new FdfComposer(this,plan,token);
        composer.AppendMarkup(data);
        // They are drawn as soon as they are there.
        using (var temporary = Next(Appended(plan,token))) composer.AddMarkupAppearances(temporary);
        return data.Annotations.Count;
    }
}
