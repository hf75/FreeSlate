using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfCollectionSession
{
    internal sealed record Association(string Relationship,string Modified,int[] Targets);
    int associationTargets;

    /// <summary>Add an embedded PDF 2.0 associated file to the catalog, one or more
    /// one-based pages, or both. The caller supplies the original file's modification time
    /// and the relationship appropriate to its content. Use WriteEncryptedPayloadWrapper
    /// for the special EncryptedPayload relationship. No local paths are accessed.</summary>
    public int AddAssociatedFile(string name,ReadOnlySpan<byte> content,string relationship,
        DateTimeOffset sourceModified,string mediaType = "application/octet-stream",string description = "",
        int? folder = null,bool catalog = true,IReadOnlyList<int>? pages = null,
        IReadOnlyList<PdfLosslessFilter>? filters = null,CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (document.Version!="2.0")
            throw new NotSupportedException("Associated files require PDF 2.0.");
        document.CheckNewRelationship(relationship);
        int count=pages?.Count ?? 0;
        if (count<0 || count>document.PageCount || count==0 && !catalog)
            throw new ArgumentException("Expected a catalog or one or more different pages.",nameof(pages));
        if ((long)associationTargets+count+(catalog ? 1 : 0)>250000)
            throw new InvalidDataException("Too many associated file references.");
        var targets=new HashSet<int>();
        if (catalog) targets.Add(0);
        for (int i=0;i<count;i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int page=pages![i];
            if (page<1 || page>document.PageCount || !targets.Add(page))
                throw new ArgumentException("Invalid or repeated association page.",nameof(pages));
        }
        var link=new Association(relationship,sourceModified.UtcDateTime.ToString("'D:'yyyyMMddHHmmss'Z'",
            CultureInfo.InvariantCulture),targets.ToArray());
        int id=AddMember(name,content,filters ?? [],mediaType,description,folder,link,cancellationToken);
        associationTargets+=targets.Count;
        return id;
    }
}

public sealed partial class PdfDocument
{
    internal bool RequiresModificationDate(int id) =>
        Version=="2.0" && Inventory.Members[id].Entry.Sources.Count!=0;

    internal void CheckNewRelationship(string relationship)
    {
        ArgumentNullException.ThrowIfNull(relationship);
        if (relationship is not ("Source" or "Data" or "Alternative" or "Supplement" or
            "FormData" or "Schema" or "Unspecified") &&
            !(relationship.Length is >4 and <=127 && relationship.All(c=>c is >= '!' and <= '~') &&
              PdfDeveloperRegistry.Classify(relationship,true)=="Second" &&
              PdfDeveloperRegistry.Lookup(relationship[..4])=="PublicListing"))
            throw new ArgumentException("Expected a PDF relationship or a registered second-class name.",nameof(relationship));
        if (relationship=="FormData" && !HasFormForAssociation)
            throw new InvalidOperationException("FormData requires an AcroForm.");
    }

    internal bool HasFormForAssociation =>
        file.Dictionary(file.Catalog.Get("AcroForm")) is { Stream:null };

    // Preserve pre-existing associations, including arrays shared by several
    // owners. Copy only the arrays that gain a new member, once per owner.
    void WriteAssociations(PdfCollectionSession session,ObjectPlan plan,
        Dictionary<int,Reference> specs,DateTime utc,CancellationToken token)
    {
        var links=new Dictionary<Dict,List<object?>>();
        int remaining=1_000_000;
        foreach (var (id,member) in session.Added)
        {
            if (member.Link is not { } link) continue;
            foreach (int target in link.Targets)
            {
                token.ThrowIfCancellationRequested();
                var owner=target==0 ? file.Catalog : Page(target).Page;
                if (target!=0 && (HasXfa || file.Name(owner.Get("Type"))!="Page" || owner.Stream!=null))
                    throw new NotSupportedException("Expected a fixed PDF page for an association.");
                if (!links.TryGetValue(owner,out var values))
                {
                    links[owner]=values=[];
                    var previous=file.Resolve(owner.Get("AF"));
                    if (previous is not (null or object?[]))
                        throw new InvalidDataException("Expected an associated file array.");
                    if (previous is object?[] existing)
                    {
                        if ((remaining-=existing.Length)<0) throw new InvalidDataException("Associated file array limit.");
                        foreach (var entry in existing)
                        {
                            token.ThrowIfCancellationRequested();
                            if (file.Dictionary(entry) is not { Stream:null } spec ||
                                file.Name(spec.Get("AFRelationship")).Length==0)
                                throw new InvalidDataException("Invalid existing association.");
                            values.Add(entry);
                        }
                    }
                }
                values.Add(specs[id]);
            }
        }
        foreach (var (owner,values) in links)
        {
            var patch=plan.Patch(owner);
            patch["AF"]=plan.Add(values.ToArray());
            if (owner!=file.Catalog && (owner.Get("LastModified")!=null || owner.Get("PieceInfo")!=null))
                patch["LastModified"]=InfoStamp(utc);
        }
    }
}
