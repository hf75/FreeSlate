using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A NoOp, or a JS handler referring to an existing named
    /// document action. The script name is text, never program code.</summary>
    public sealed record PdfRequirementHandlerDeclaration(string Kind,string? ScriptName=null);

    /// <summary>One author-selected processor requirement. Omitted values remain
    /// absent. Encryption uses the existing file's encryption dictionary. To
    /// retain a signature profile, select the zero-based slot of an original
    /// signature requirement. No cryptographic dictionary is synthesized.</summary>
    public sealed record PdfRequirementDeclaration(string Kind)
    {
        public string? Version { get; init; }
        public PdfDeveloperExtension? Extension { get; init; }
        public int? Penalty { get; init; }
        public IReadOnlyList<PdfRequirementHandlerDeclaration>? Handlers { get; init; }
        public int? SignatureProfileIndex { get; init; }
    }

    public sealed partial class PdfDocument
    {
        void BuildRequirements(ObjectPlan plan,IReadOnlyList<PdfRequirementDeclaration> items,
            string target,CancellationToken token)
        {
            if (items.Count==0 && file.Catalog.Get("Requirements")==null) return;
            RequireDocumentChange();
            if (items.Count==0)
            {
                plan.Patch(file.Catalog)["Requirements"]=null;
                return;
            }
            if (target is not ("1.7" or "2.0"))
                throw new NotSupportedException("Document requirements start in PDF 1.7.");
            bool modern=target=="2.0";
            int budget=65536, bytes=16_777_216;
            if (items.Count>budget || !modern && items.Count>8191)
                throw new ArgumentException("Too many PDF requirements.");
            var saved=new object?[items.Count];
            HashSet<string>? uniqueScripts=null;
            var profiles=new Dictionary<Dict,Reference>();
            Reference? protection=null;
            void Charge(int size)
            {
                if (size>bytes) throw new ArgumentException("PDF requirement data limit.");
                bytes-=size;
            }

            HashSet<string> ScriptKeys()
            {
                var keys=new HashSet<string>(StringComparer.Ordinal);
                var seen=new HashSet<string>(StringComparer.Ordinal);
                foreach (var (key,raw) in file.NamedEntries("JavaScript",1024))
                {
                    token.ThrowIfCancellationRequested();
                    string name=file.Text(key);
                    if (!seen.Add(name)) keys.Remove(name);
                    else if (file.Dictionary(raw) is { Stream:null } action &&
                        file.Name(action.Get("S"))=="JavaScript" &&
                        file.Resolve(action.Get("JS")) is byte[] or Dict { Stream:not null })
                        keys.Add(name);
                }
                return keys;
            }

            for (int i=0;i<saved.Length;i++)
            {
                token.ThrowIfCancellationRequested();
                var item=items[i] ?? throw new ArgumentException("Expected a PDF requirement.");
                string kind=item.Kind;
                if (--budget<0 || kind is not { Length:>0 and <=127 } ||
                    RequirementSupport(kind,false)=="Unknown" &&
                    PdfDeveloperRegistry.Classify(kind,true) is not ("Second" or "Third"))
                    throw new ArgumentException("Invalid or unqualified PDF requirement name.");
                if (!modern && (kind!="EnableJavaScripts" || item.Penalty!=null || item.Version!=null ||
                    item.Extension!=null || item.Handlers!=null || item.SignatureProfileIndex!=null))
                    throw new ArgumentException("PDF 1.7 permits EnableJavaScripts without PDF 2.0 entries or RH.");
                var body=new Dict { ["Type"]="Requirement", ["S"]=kind };
                if (item.Penalty is int penalty)
                {
                    if (penalty is <0 or >100) throw new ArgumentException("Invalid PDF requirement penalty.");
                    body["Penalty"]=penalty;
                }
                if (item.Version is { } version)
                {
                    if (!ValidVersion(version,kind) || item.Extension!=null)
                        throw new ArgumentException("Invalid PDF requirement version.");
                    body["V"]=version;
                }
                if (item.Extension is { } spec)
                {
                    if (kind is "U3D" or "PRC" || !PdfDeveloperRegistry.ValidPrefix(spec.Prefix))
                        throw new ArgumentException("Expected one vendor-specific PDF extension.");
                    Charge(spec.DocumentationUrl?.Length ?? 0);
                    Charge(spec.ExtensionRevision?.Length ?? 0);
                    var dictionary=DeveloperDeclaration(spec,target);
                    body["V"]=new Dict { [spec.Prefix]=spec.InArray ? new object?[]{dictionary} : dictionary };
                }
                if (kind=="Encryption")
                    body["Encrypt"]=protection??=file.RequirementEncryptionReference(plan);
                if (item.SignatureProfileIndex is int index)
                {
                    var existing=file.Array(file.Catalog.Get("Requirements"));
                    if (kind is not ("DigSig" or "DigSigMDP" or "DigSigValidation") ||
                        (uint)index>=existing.Length ||
                        file.Dictionary(existing[index]) is not { Stream:null } original ||
                        file.Name(original.Get("S")) is not ("DigSig" or "DigSigMDP" or "DigSigValidation") ||
                        original.Get("DigSig") is not { } raw ||
                        file.Dictionary(raw) is not { Stream:null } profile || !ValidSignatureProfile(profile))
                        throw new ArgumentException("Expected an existing signature requirement profile.");
                    if (raw is Reference id) body["DigSig"]=id;
                    else
                    {
                        if (!profiles.TryGetValue(profile,out var existingId))
                            profiles[profile]=existingId=plan.Add(profile);
                        body["DigSig"]=existingId;
                    }
                }
                if (item.Handlers is { } handlers)
                {
                    if ((budget-=handlers.Count)<0) throw new ArgumentException("Too many PDF requirement handlers.");
                    var list=new object?[handlers.Count];
                    for (int j=0;j<list.Length;j++)
                    {
                        token.ThrowIfCancellationRequested();
                        if (handlers[j] is not { Kind:"JS" or "NoOp" } action)
                            throw new ArgumentException("Expected a JS or NoOp requirement handler.");
                        var handler=new Dict { ["Type"]="ReqHandler", ["S"]=action.Kind };
                        if (action.ScriptName is { } name)
                        {
                            if (action.Kind!="JS" || name.Length>bytes ||
                                !(uniqueScripts??=ScriptKeys()).Contains(name))
                                throw new ArgumentException("Expected a unique named document action.");
                            byte[] label=PdfFile.TextBytes(name);
                            Charge(label.Length+1);
                            handler["Script"]=label;
                        }
                        list[j]=handler;
                    }
                    body["RH"]=list.Length==1 ? list[0] : list;
                }
                saved[i]=body;
            }
            plan.Patch(file.Catalog)["Requirements"]=saved;
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // Keep a direct Encrypt entry in the trailer unchanged. A declaration
        // inside the document is ordinary protected data, so write it through
        // the normal object writer once and refer to it in every requirement.
        internal Reference RequirementEncryptionReference(ObjectPlan plan)
        {
            object? raw=trailer.Get("Encrypt");
            if (security==null || Dictionary(raw) is not { Stream:null } encryption)
                throw new NotSupportedException("Requiring encryption needs the current encryption dictionary.");
            return raw is Reference id ? id : plan.Add(ObjectPlan.Copy(encryption));
        }
    }
}
