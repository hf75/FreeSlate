namespace FreeSlate
{
    /// <summary>File specification and payload accounting. Uses count
    /// references in known positions. Dictionaries and programs are counted
    /// by identity. No member names, byte strings or paths are returned.</summary>
    public sealed record PdfAttachmentInspection(
        int Uses,int SimpleUses,int DirectUses,int IndirectUses,int InvalidUses,
        int Specifications,int AssociatedSpecifications,int MediaSpecifications,
        int PayloadSpecifications,int EmbeddedStreams,int LinkedStreams,int RelatedEntries,
        int AvailableStreams,int UnavailableStreams,int CheckedSizes,int CheckedDigests,
        long CheckedBytes,int Fields,int Items,int Folders,int ComparedValues,int ExternalSpecifications,
        IReadOnlyDictionary<string,int> Roles,IReadOnlyDictionary<string,int> Relationships);
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly Dictionary<string,int> referenceRoles=new(StringComparer.Ordinal);
        readonly HashSet<Dict> mediaFileDefinitions=[];
        int uses, simpleFileUses, directFileUses, indirectFileUses, invalidFileUses;

        internal void NoteFileUse(string role,object raw,int? owner,int? page)
        {
            if (diagnostics==null) return;
            uses++;
            referenceRoles[role]=referenceRoles.GetValueOrDefault(role)+1;
            var target=Resolve(raw);
            if (target is Dict {Stream:null} spec)
            {
                if (raw is Reference) indirectFileUses++;
                else directFileUses++;
                NoteFileSpec(spec,owner,role is "AF" or "MCAF");
                if (role is "RichMediaAsset" or "RichMediaInstance" or "ActivationScript")
                    mediaFileDefinitions.Add(spec);
                return;
            }
            if (target is byte[] && role is not ("AF" or "MCAF" or "EmbeddedFiles" or "RichMediaAsset" or
                "RichMediaInstance" or "ActivationScript" or "OutputProfile" or "PronunciationLexicon"))
            {
                simpleFileUses++;
                if (Version=="1.7") diagnostics.Advise("IndexedFileSpecification",
                    "For maintenance prefer an indirect file specification dictionary with Type Filespec.",owner,"7.11.7");
                CheckPortableName((byte[])target,owner,page);
                return;
            }
            invalidFileUses++;
            var saved=(diagnostics.ObjectNumber,diagnostics.Page);
            diagnostics.ObjectNumber=owner;
            diagnostics.Page=page;
            try { Violation("7.11.1","attachment.owner","Invalid file specification for the "+role+" entry."); }
            finally { (diagnostics.ObjectNumber,diagnostics.Page)=saved; }
        }

        // ISO 32000-1 Table 45, ISO 32000-2 Table 44 and correction
        // 155. PDF name escapes have already been decoded. Test the MIME
        // token syntax separately from registration of individual types.
        internal static bool EmbeddedType(string media,bool modern)
        {
            if (!modern && PdfDeveloperRegistry.Classify(media,false)=="Second" &&
                PdfDeveloperRegistry.Lookup(media[..4])=="PublicListing") return true;
            int slash=media.IndexOf('/');
            if (slash<=0 || slash==media.Length-1 || slash!=media.LastIndexOf('/')) return false;
            static bool Token(ReadOnlySpan<char> value,bool pdf20)
            {
                if (value.SequenceEqual("*")) return false;
                foreach (char ch in value)
                    if (ch<=' ' || ch>'~' || "()<>@,;:\\\"/[]?=".Contains(ch) || pdf20 && ch=='#') return false;
                return true;
            }
            return Token(media.AsSpan(0,slash),modern) && Token(media.AsSpan(slash+1),modern);
        }

        sealed partial class AttachmentChecks
        {
            readonly Dictionary<string,int> relationships=new(StringComparer.Ordinal);
            readonly HashSet<Dict> checkedAssociated=[], checkedMedia=[];
            int available, unavailable, checkedSizes, checkedDigests, relatedEntries, externalFiles;
            long checkedBytes;

            public PdfAttachmentInspection Summary() => new(file.uses,file.simpleFileUses,file.directFileUses,
                file.indirectFileUses,file.invalidFileUses,checkedFiles.Count,file.associatedSpecifications.Count,
                richMediaFiles.Count,payloads.Count,checkedStreams.Count,linked.Count,relatedEntries,
                available,unavailable,checkedSizes,checkedDigests,checkedBytes,fields.Count,checkedItems.Count,
                folderIds.Count,comparedValues,externalFiles,file.referenceRoles.AsReadOnly(),relationships.AsReadOnly());

            void Relationship(Dict spec)
            {
                var value=Get(spec,"AFRelationship");
                bool linked=file.associatedSpecifications.Contains(spec);
                if (value==null && !linked) return;
                if (value is not string { Length:>0 } name)
                {
                    if (value!=null || modern)
                        Error("14.13.1","relationship","A file association requires a nonempty AFRelationship name.");
                    return;
                }
                // Extension relationships are permitted. They do not
                // authorize operations or disclose application names.
                string group=name switch
                {
                    "Source" or "Data" or "Alternative" or "Supplement" or "EncryptedPayload" or
                    "FormData" or "Schema" or "Unspecified" => name,
                    _ => "Custom"
                };
                if (modern && group=="Custom" && PdfDeveloperRegistry.Classify(name,true)!="Second")
                    report.Advise("AssociatedRelationshipName","Use a second-class name for a custom file relationship.",
                        spec.Number,"7.11.3");
                relationships[group]=relationships.GetValueOrDefault(group)+1;
            }

            void LinkedMetadata(Dict spec)
            {
                if (file.Dictionary(spec.Get("EF")) is not { } ef) return;
                foreach (string key in new[]{"F","UF"})
                {
                    Step();
                    if (file.Dictionary(ef.Get(key)) is not { Stream:not null } target) continue;
                    report.ObjectNumber=target.Number;
                    if (richMediaFiles.Contains(spec) && checkedMedia.Add(target) && Get(target,"Subtype")==null)
                        Error(Embedded,"assetMediaType","A RichMedia asset requires a media type.");
                    if (!file.associatedSpecifications.Contains(spec) || !checkedAssociated.Add(target)) continue;
                    if (Get(target,"Subtype")==null)
                        Error(Embedded,"associatedMediaType","An embedded associated file requires a media type.");
                    if (file.Dictionary(target.Get("Params")) is not { Stream:null } parameters)
                        Error(Embedded,"associatedParams","An associated embedded file requires Params.");
                    else if (Get(parameters,"ModDate")==null)
                        Error(Embedded,"associatedModDate","An associated embedded file requires a modification date.");
                }
            }
        }
    }
}
