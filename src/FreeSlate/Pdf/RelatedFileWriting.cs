using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfCollectionSession
{
    internal sealed class Companions(bool hasUnicode)
    {
        internal readonly bool HasUnicode = hasUnicode;
        internal readonly Dictionary<string,Reference> Original = new(StringComparer.OrdinalIgnoreCase);
        internal readonly Dictionary<string,Addition> New = new(StringComparer.OrdinalIgnoreCase);
        internal int Count => Original.Count + New.Count;

        internal static string Fallback(string name) =>
            new(name.Select(c => c is >= ' ' and <= '~' ? c : '_').ToArray());

        internal static string FileName(string primary,string extension)
        {
            if (extension is not { Length: > 0 and <= 254 } ||
                !char.IsAsciiLetterOrDigit(extension[0]) ||
                extension.Any(c => !char.IsAsciiLetterOrDigit(c) && c is not ('_' or '-')))
                throw new ArgumentException("Expected a single portable extension without its dot.",nameof(extension));
            string name=Fallback(primary);
            int dot=name.LastIndexOf('.');
            string result=(dot > 0 ? name[..dot] : name) + "." + extension;
            CheckName(result);
            if (string.Equals(name,result,StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A related file would have the same name as the primary file.");
            return result;
        }

        internal void CheckRename(string primary)
        {
            foreach (var suffix in Original.Keys.Concat(New.Keys)) _=FileName(primary,suffix);
        }
    }

    internal readonly Dictionary<int,Companions> Groups=[];
    int relatedCount;

    // Retrieve only unambiguous groups whose names can be regenerated after a rename.
    // Read-only inventory supports arbitrary RF names and per-platform mappings.
    Companions? ForEdit(int id,bool renaming)
    {
        if (Groups.TryGetValue(id,out var group)) return group;
        if (Added.ContainsKey(id)) return renaming ? null : new(true);
        var original=document.ReadCompanions(id,renaming);
        if (original!=null && original.Count+relatedCount>65536)
            throw new InvalidDataException("Too many related files in this collection edit.");
        return original;
    }

    void Track(int id,Companions group)
    {
        if (Groups.TryAdd(id,group)) relatedCount+=group.Count;
    }

    /// <summary>Embed a file related to a portfolio member by changing its extension.
    /// Supply the extension without the dot. Returns the current name in the RF array.
    /// The group follows subsequent changes to the specification's file name.</summary>
    public string AddRelatedFile(int id,string extension,ReadOnlySpan<byte> content,
        string mediaType = "application/octet-stream",IReadOnlyList<PdfLosslessFilter>? filters = null,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        string name=Companions.FileName(Item(id).Name,extension);
        CheckMedia(mediaType);
        Authorize();
        var group=ForEdit(id,false)!;
        if (group.New.ContainsKey(extension) || group.Original.ContainsKey(extension))
            throw new ArgumentException("Duplicate related file extension.",nameof(extension));
        if (group.Count>=4095 || relatedCount+(Groups.ContainsKey(id) ? 0 : group.Count)>=65536)
            throw new InvalidDataException("Too many related files in this collection edit.");
        var file=PrepareFile(content,mediaType,filters ?? [],cancellationToken);
        Track(id,group);
        group.New.Add(extension,file);
        relatedCount++;
        Touch(Item(id).FolderId);
        return name;
    }
}

public sealed partial class PdfDocument
{
    internal PdfCollectionSession.Companions? ReadCompanions(int id,bool renaming)
    {
        static NotSupportedException Ambiguous() =>
            new("Editing related files requires one shared primary stream and an unambiguous extension-based group.");
        var spec=Inventory.Members[id].Spec;
        var raw=file.Resolve(spec.Get("RF"));
        if (renaming && raw==null) return null;
        if (raw is not (null or Dict {Stream:null}) || file.Resolve(spec.Get("FS"))!=null ||
            file.Dictionary(spec.Get("EF")) is not { Stream:null } ef ||
            ef.Keys.Any(k=>k is not ("F" or "UF")) ||
            ef.Get("F") is not Reference primary ||
            file.Dictionary(primary) is not { Stream:not null } embedded ||
            file.Name(embedded.Get("Type"))!="EmbeddedFile" || embedded.ExplicitCryptFilter!=null ||
            file.Resolve(spec.Get("F")) is not byte[] original ||
            !original.AsSpan().SequenceEqual(Encoding.ASCII.GetBytes(
                PdfCollectionSession.Companions.Fallback(Inventory.Members[id].Entry.Name))))
            throw Ambiguous();
        file.CheckAssetGrant(embedded);
        bool hasUnicode=ef.Get("UF")!=null;
        if (hasUnicode && (!primary.Equals(ef.Get("UF")) || file.Resolve(spec.Get("UF")) is not byte[]))
            throw Ambiguous();
        var result=new PdfCollectionSession.Companions(hasUnicode);
        if (raw is not Dict rf) return result;
        if (rf.Count!=(hasUnicode ? 2 : 1) ||
            file.Resolve(rf.Get("F")) is not object?[] pairs || pairs.Length>8190 || pairs.Length%2!=0 ||
            hasUnicode && !ReferenceEquals(file.Resolve(rf.Get("UF")),pairs)) throw Ambiguous();
        for (int i=0;i<pairs.Length;i+=2)
        {
            if (file.Resolve(pairs[i]) is not byte[] bytes || bytes.Length>255 ||
                pairs[i+1] is not Reference reference ||
                file.Dictionary(reference) is not { Stream:not null } companion ||
                file.Name(companion.Get("Type"))!="EmbeddedFile" || companion.ExplicitCryptFilter!=null)
                throw Ambiguous();
            file.CheckAssetGrant(companion);
            string name=Encoding.Latin1.GetString(bytes);
            string extension=name[(name.LastIndexOf('.')+1)..];
            if (name!=PdfCollectionSession.Companions.FileName(Inventory.Members[id].Entry.Name,extension) ||
                !result.Original.TryAdd(extension,reference)) throw Ambiguous();
        }
        return result;
    }
}
