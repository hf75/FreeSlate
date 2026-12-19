using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A pending external media reference. Names, file systems and content
    /// types are untrusted metadata. ReferenceIndex is local to this media item
    /// and remains stable when a different reference is supplied first.</summary>
    public sealed record PdfMediaReference(int MediaIndex,int ReferenceIndex,string Name,
        string FileSystem,string ContentType);

    public sealed partial class PdfDocument
    {
        sealed record MediaBinding(PdfMediaReference Request,object Specification,List<PdfMediaAsset> Assets);
        Dictionary<(int Media,int Reference),MediaBinding> pendingMedia=[];
        long suppliedBytes;

        /// <summary>List the outstanding movie and screen file specifications.
        /// This method never opens the file or follows the URL.</summary>
        public IReadOnlyList<PdfMediaReference> PendingMedia(int mediaIndex)
        {
            CheckExtraction();
            _=MediaOwner(mediaIndex);
            return Array.AsReadOnly(pendingMedia.Values.Where(b=>b.Request.MediaIndex==mediaIndex)
                .Select(b=>b.Request).OrderBy(r=>r.ReferenceIndex).ToArray());
        }

        /// <summary>Associate an already acquired byte sequence with one request
        /// returned by this document. The returned zero-based asset index can be
        /// used for ReadMediaAsset. No asset can be overwritten or rebound.</summary>
        public int SupplyMedia(PdfMediaReference request,ReadOnlyMemory<byte> data)
        {
            CheckExtraction();
            ArgumentNullException.ThrowIfNull(request);
            if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
            var key=(request.MediaIndex,request.ReferenceIndex);
            if (!pendingMedia.TryGetValue(key,out var entry) || !ReferenceEquals(entry.Request,request))
                throw new ArgumentException("Foreign or stale media reference.",nameof(request));
            const int limit=128*1024*1024;
            if (data.IsEmpty || data.Length>limit-suppliedBytes || file.SuppliedMedia.Count>=1024)
                throw new InvalidDataException("Supplied media size or item limit.");
            var media=Media[request.MediaIndex];
            var stream=new Dict { Stream=data.ToArray(),CryptProcessed=true,["Type"]="EmbeddedFile" };
            var streams=mediaStreams[request.MediaIndex];
            int id=streams.Count;
            file.SuppliedMedia.Add((media.Page,media.AnnotationIndex,entry.Specification),stream);
            streams.Add(stream);
            entry.Assets.Add(new(request.Name,request.ContentType,stream.Stream.LongLength)
            {
                Supplied=true,
                SourceUrl=request.FileSystem=="URL" && PdfMediaPlan.ValidMediaUrl(request.Name) ? request.Name : null
            });
            suppliedBytes+=data.Length;
            pendingMedia.Remove(key);
            return id;
        }

        PdfMediaReference? DescribePendingMedia(object value,string type,string content,int mediaIndex,int slot)
        {
            object? raw=value;
            string system="";
            if (value is Dict spec)
            {
                if (spec.Stream!=null || file.Resolve(spec.Get("EF"))!=null ||
                    file.Resolve(spec.Get("Type")) is not (null or "Filespec") ||
                    type=="Screen" && file.Name(spec.Get("Type"))!="Filespec") return null;
                system=file.Name(spec.Get("FS"));
                raw=file.Resolve(spec.Get("UF")) ?? file.Resolve(spec.Get("F"));
            }
            else if (type!="Movie") return null;
            if (raw is not byte[] { Length:>0 and <=65535 } name ||
                system=="URL" && !PdfFile.IsFileUrl(name)) return null;
            return new(mediaIndex,slot,file.Text(name),system,content);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // PDF dictionary and byte-string identities are document-local. Even
        // repeated text or a shared file specification on two annotations does
        // not grant another annotation access to the supplied bytes.
        internal readonly Dictionary<(int Page,int Annotation,object Specification),Dict> SuppliedMedia=[];
    }
}
