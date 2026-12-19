using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public enum PdfAssociationScope
{
    Catalog,Page,StructureElement,DocumentPart,Annotation,Image,Form,Metadata,MarkedContent
}

/// <summary>Use a one-based Page for a page or graphics association. MarkedContent
/// with a Property binds the named AF sequence in that page's content. Without
/// a Property the entire page content is wrapped in a new outer sequence.
/// Other component scopes use an existing indirect ObjectNumber.</summary>
public sealed record PdfAssociationTarget(PdfAssociationScope Scope,int? Page=null,int? ObjectNumber=null,
    string? Property=null);

/// <summary>Link a new file to specific owners, or reuse an existing indirect
/// file specification. A null Content declares an external file. Embedded
/// content requires the latest source modification date and uses an indirect
/// specification. Direct is available only for new external specifications.</summary>
public sealed record PdfAssociationEdit(IReadOnlyList<PdfAssociationTarget> Targets)
{
    public int? ExistingSpecification { get; init; }
    public string? Name { get; init; }
    public string? Relationship { get; init; }
    public string? Description { get; init; }
    public string? MediaType { get; init; }
    public DateTimeOffset? SourceModified { get; init; }
    public byte[]? Content { get; init; }
    public bool Direct { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Append PDF 2.0 associations without changing the collection or
    /// EmbeddedFiles name tree. No path is opened. Use a collection session
    /// when a new embedded file also needs a name-tree entry.</summary>
    public void WriteAssociatedFilesCopy(Stream output,IReadOnlyList<PdfAssociationEdit> edits,
        bool compressObjects=false,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(edits);
        WriteIncrementalCopy(output,new PdfRevisionEdit { Associations=edits,CompressObjects=compressObjects },cancellationToken);
    }

    void BuildAssociationChanges(ObjectPlan plan,IReadOnlyList<PdfAssociationEdit> edits,DateTime utc,
        CancellationToken token,ref byte[]? xmp)
    {
        RequireDocumentChange();
        if (Version!="2.0") throw new NotSupportedException("Associated files require PDF 2.0.");
        if (edits.Count is 0 or >100_000) throw new ArgumentException("Expected associated file edits.");
        if (Inventory.Members.Any(m=>m.Spec.Get("EP")!=null || m.Entry.Relationship=="EncryptedPayload"))
            throw new UnauthorizedAccessException("Cannot modify an encrypted payload wrapper.");
        var grouped=new Dictionary<PdfAssociationTarget,List<object>>();
        var needed=new HashSet<int>();
        int remaining=1_000_000;
        long bytes=PdfFile.Limit;
        foreach (var edit in edits)
        {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(edit);
            if (edit.Targets is not { Count:>0 } || (remaining-=edit.Targets.Count)<0)
                throw new ArgumentException("Expected one or more association targets.");
            object newFile=AssociationSpecification(plan,edit,ref bytes);
            var unique=new HashSet<PdfAssociationTarget>();
            foreach (var target in edit.Targets)
            {
                token.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(target);
                bool page=target.Scope is PdfAssociationScope.Page or PdfAssociationScope.MarkedContent;
                bool component=!page && target.Scope!=PdfAssociationScope.Catalog;
                if (!Enum.IsDefined(target.Scope) || page!=target.Page.HasValue || component!=target.ObjectNumber.HasValue ||
                    target.Property!=null && target.Scope!=PdfAssociationScope.MarkedContent || !unique.Add(target))
                    throw new ArgumentException("Invalid or repeated association target.");
                if (target.ObjectNumber is int id) needed.Add(id);
                if (!grouped.TryGetValue(target,out var group)) grouped.Add(target,group=[]);
                group.Add(newFile);
            }
        }
        // Match live typed owners. A dictionary with the same keys in an
        // unrelated extension cannot be selected by supplying its number.
        var components=new Dictionary<int,(Dict Owner,string Scope)>();
        if (needed.Count>0)
            foreach (var location in ComponentDictionaries(token))
                if (location.Owner.Number is int n && needed.Contains(n) && AssociationScope(location) is { } scope &&
                    (scope is "Image" or "Form" or "Metadata" || location.Role is "DocumentPart" or "Annotation" or "StructureElement"))
                    components.TryAdd(n,(location.Owner,scope));

        var properties=new Dictionary<int,Dict>();
        var scans=new Dictionary<int,PropertyScan>();
        foreach (var (target,entries) in grouped)
        {
            token.ThrowIfCancellationRequested();
            int number=target.Page ?? 0;
            if (target.Page!=null && HasXfa)
                throw new NotSupportedException("Expected fixed PDF pages for associations.");
            if (target.Scope==PdfAssociationScope.MarkedContent)
            {
                MarkPage(number,target.Property,entries);
                continue;
            }

            Dict owner;
            if (target.Scope==PdfAssociationScope.Catalog) owner=file.Catalog;
            else if (target.Scope==PdfAssociationScope.Page) owner=Page(number).Page;
            else if (target.ObjectNumber is int id && components.TryGetValue(id,out var entry) &&
                entry.Scope==target.Scope.ToString() &&
                (target.Scope!=PdfAssociationScope.DocumentPart || PartSelection.ByNumber.ContainsKey(id)))
                owner=entry.Owner;
            else throw new ArgumentException("The selected object is not an owner of the requested kind.");

            var patch=plan.Patch(owner);
            var array=Append(owner.Get("AF"),entries);
            patch["AF"]=array;
            if (target.Scope==PdfAssociationScope.Page &&
                (owner.Get("PieceInfo")!=null || owner.Get("LastModified")!=null)) patch["LastModified"]=InfoStamp(utc);
            if (owner.Stream==null) continue;
            if (owner.Get("F")!=null || owner.OpenEmbedded!=null)
                throw new NotSupportedException("Cannot rewrite an external or unavailable stream.");
            file.CheckAssetGrant(owner);
            patch.Stream=owner.Stream;
            if (target.Scope==PdfAssociationScope.Metadata && file.Dictionary(file.Catalog.Get("Metadata"))==owner)
            {
                // A catalog timestamp update may already have prepared a new
                // packet or separated the shared document and component uses.
                // Write one definition for each object number in this revision.
                if (xmp!=null)
                {
                    patch.Stream=xmp;
                    xmp=null;
                    patch["DL"]=patch["Filter"]=patch["DecodeParms"]=null;
                    if ((owner.ExplicitCryptFilter ?? (owner.ClearMetadata && file.NewMetadataClear ? "Identity" : null)) is { } filter)
                    {
                        patch["Filter"]="Crypt";
                        patch["DecodeParms"]=new Dict { ["Name"]=filter };
                    }
                }
                else if (plan.Patch(file.Catalog).Get("Metadata") is Reference replacement && replacement.Id>=plan.First &&
                    plan.Added[replacement.Id-plan.First] is Dict detached) detached["AF"]=array;
            }
        }

        Reference Append(object? raw,List<object> additions)
        {
            var previous=file.Resolve(raw);
            if (previous is not (null or object?[]))
                throw new InvalidDataException("Expected an associated file array.");
            var items=new List<object>();
            var known=new HashSet<Reference>();
            if (previous is object?[] prior)
            {
                if ((remaining-=prior.Length)<0) throw new InvalidDataException("Associated file array limit.");
                foreach (var obj in prior)
                {
                    token.ThrowIfCancellationRequested();
                    if (obj==null || file.Dictionary(obj) is not { Stream:null } spec ||
                        file.Name(spec.Get("AFRelationship")).Length==0)
                        throw new InvalidDataException("Invalid previous associated file specification.");
                    if (obj is Reference id) known.Add(id);
                    items.Add(obj);
                }
            }
            foreach (var obj in additions)
            {
                if (obj is Reference id && !known.Add(id))
                    throw new ArgumentException("Duplicate associated file reference.");
                items.Add(obj);
            }
            return plan.Add(items.ToArray());
        }

        void MarkPage(int pageNumber,string? property,List<object> additions)
        {
            var source=Page(pageNumber);
            var patch=plan.Patch(source.Page);
            if (ReadTraps(pageNumber).Count>0)
                throw new NotSupportedException("Changing this page's resources would invalidate saved trap networks.");
            if (!properties.TryGetValue(pageNumber,out var table))
            {
                var resources=ObjectPlan.Copy(source.Resources);
                if (file.Resolve(resources.Get("Properties")) is not (null or Dict { Stream:null }))
                    throw new InvalidDataException("Invalid page Properties dictionary.");
                properties.Add(pageNumber,table=ObjectPlan.Copy(file.Dictionary(resources.Get("Properties"))));
                resources["Properties"]=table;
                patch["Resources"]=resources;
                if (source.Page.Get("PieceInfo")!=null || source.Page.Get("LastModified")!=null)
                    patch["LastModified"]=InfoStamp(utc);
            }
            if (property!=null)
            {
                if (file.Dictionary(table.Get(property)) is not { Stream:null } original)
                    throw new ArgumentException("Expected a named page property dictionary.");
                if (!scans.TryGetValue(pageNumber,out var scan))
                    scans.Add(pageNumber,scan=ReadProperties(pageNumber,token));
                bool used=false;
                foreach (var use in scan.Uses)
                {
                    if (--remaining<0) throw new InvalidDataException("Marked-content association limit.");
                    if (use.Properties!=original || use.Location.Name!=property || use.Location.Tag!="AF") continue;
                    if (use.Location.Range.End==null)
                        throw new InvalidDataException("An AF association requires a complete sequence, not a point.");
                    if (use.Location.Range.Program.Kind=="Page") used=true;
                }
                if (!used) throw new ArgumentException("No page AF sequence refers to the selected property.");
                var copy=ObjectPlan.Copy(original);
                copy["MCAF"]=Append(original.Get("MCAF"),additions);
                table[property]=plan.Add(copy);
                return;
            }

            var contents=source.Page.Get("Contents");
            var prior=file.Resolve(contents) is object?[] streams ? streams : new[] { contents };
            if (prior.Length==0 || (remaining-=prior.Length)<0 ||
                prior.Any(r=>r is not Reference || file.Dictionary(r)?.Stream==null))
                throw new InvalidDataException("Expected local page content streams.");
            int suffix=0;
            string name;
            do
            {
                if (--remaining<0) throw new InvalidDataException("Associated property name limit.");
                name=FormattableString.Invariant($"AFSource{suffix++}");
            } while (table.ContainsKey(name));
            table[name]=plan.Add(new Dict { ["MCAF"]=Append(null,additions) });
            var begin=plan.Add(new Dict { Stream=Encoding.ASCII.GetBytes("/AF /"+name+" BDC\n") });
            var end=plan.Add(new Dict { Stream="\nEMC\n"u8.ToArray() });
            patch["Contents"]=new object?[] { begin }.Concat(prior).Append(end).ToArray();
        }
    }

    object AssociationSpecification(ObjectPlan plan,PdfAssociationEdit edit,ref long remaining)
    {
        if (edit.ExistingSpecification is int id)
        {
            if (edit.Direct || edit.Name!=null || edit.Description!=null || edit.MediaType!=null ||
                edit.SourceModified!=null || edit.Content!=null || edit.Relationship!=null)
                throw new ArgumentException("The existing file specification already supplies the file information.");
            if (file.ActiveObject(id) is not Dict { Stream:null } existing ||
                file.Resolve(existing.Get("Type")) is not (null or "Filespec") ||
                file.Resolve(existing.Get("F")) is not byte[] || existing.Get("EP")!=null)
                throw new ArgumentException("Expected an existing file specification.");
            CheckNewRelationship(file.Name(existing.Get("AFRelationship")));
            if (file.Resolve(existing.Get("EF")) is { } embedded)
            {
                if (file.Name(existing.Get("Type"))!="Filespec" || embedded is not Dict { Stream:null } ef || ef.Get("F")==null)
                    throw new InvalidDataException("Invalid embedded file dictionary.");
                foreach (string key in new[]{"F","UF"})
                    if (ef.Get(key) is { } raw)
                    {
                        if (raw is not Reference || file.Dictionary(raw) is not { Stream:not null } stream ||
                            !PdfFile.EmbeddedType(file.Name(stream.Get("Subtype")),true) ||
                            !file.ValidDate(file.Resolve(file.Dictionary(stream.Get("Params"))?.Get("ModDate"))))
                            throw new InvalidDataException("An embedded association requires a media type and modification date.");
                        file.CheckAssetGrant(stream);
                    }
            }
            return file.ReferenceTo(existing);
        }
        if (edit.Name is not { Length:>0 and <=65535 } name || name.Contains('\0') ||
            edit.Relationship==null || edit.Description?.Length>1_000_000)
            throw new ArgumentException("Expected an associated file name and relationship.");
        CheckNewRelationship(edit.Relationship);
        if ((remaining-=name.Length+(edit.Description?.Length ?? 0))<0)
            throw new InvalidDataException("Associated file text limit.");
        var spec=new Dict
        {
            ["Type"]="Filespec",["AFRelationship"]=edit.Relationship,["UF"]=PdfFile.TextBytes(name),
            ["F"]=Encoding.ASCII.GetBytes(PdfCollectionSession.Companions.Fallback(name))
        };
        if (edit.Description!=null) spec["Desc"]=PdfFile.TextBytes(edit.Description);
        if (edit.Content is { } data)
        {
            if (edit.Direct || edit.SourceModified is not { } modified)
                throw new ArgumentException("Embedding requires an indirect specification and the original modification date.");
            string media=edit.MediaType ?? "application/octet-stream";
            if (!PdfFile.EmbeddedType(media,true)) throw new ArgumentException("Invalid embedded file media type.");
            if ((remaining-=data.Length)<0) throw new InvalidDataException("Associated file size limit.");
            var stream=plan.Add(new Dict
            {
                ["Type"]="EmbeddedFile",["Subtype"]=media,["Filter"]="FlateDecode",Stream=PdfFile.Deflated(data),
                ["Params"]=new Dict
                {
                    ["Size"]=data.Length,["ModDate"]=InfoStamp(modified.UtcDateTime),
                    ["CheckSum"]=MD5.HashData(data)
                }
            });
            spec["EF"]=new Dict { ["F"]=stream,["UF"]=stream };
        }
        else if (edit.SourceModified!=null || edit.MediaType!=null)
            throw new ArgumentException("Source dates and media types apply to embedded data.");
        return edit.Direct ? spec : plan.Add(spec);
    }
}
