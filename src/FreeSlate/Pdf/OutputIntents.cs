using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>One possible print or display condition on the effective page.
    /// No remote profile, registry or file path is opened.</summary>
    public sealed record PdfOutputIntent(int Index, bool PageSpecific, string Subtype, string Identifier,
        string Description, string Registry, string Info, bool HasEmbeddedProfile, bool HasProfileReference,
        IReadOnlyList<string> SpectralInks)
    {
        public string DisplayLabel => string.IsNullOrWhiteSpace(Description) ? Identifier : Description;

        /// <summary>The caller identifies recognised conditions using the
        /// applicable registry. An unlisted condition needs both an Info
        /// label and a direct destination profile in the PDF.</summary>
        public bool HasProductionData(bool registered) => !string.IsNullOrWhiteSpace(Identifier) &&
            (registered && Identifier!="Custom" || HasEmbeddedProfile && !string.IsNullOrWhiteSpace(Info));
    }

    public sealed partial class PdfDocument
    {
        /// <summary>Zero-based choice in the effective output intent array.
        /// Null uses the first compatible embedded profile for each space.</summary>
        public int? OutputIntentIndex { get; set; }

        public IReadOnlyList<PdfOutputIntent> OutputIntents(int page)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            var owner = Page(page).Page;
            bool local = file.Resolve(owner.Get("OutputIntents")) != null;
            var intents = file.Array((local ? owner : file.Catalog).Get("OutputIntents"));
            if (intents.Length > 4096) throw new InvalidDataException("Output intent count limit.");
            List<PdfOutputIntent> result = [];
            for (int i = 0; i < intents.Length; i++)
            {
                if (file.Dictionary(intents[i]) is not { Stream: null } entry) continue;
                result.Add(new(i,local,file.Name(entry.Get("S")),file.Text(entry.Get("OutputConditionIdentifier")),
                    file.Text(entry.Get("OutputCondition")),file.Text(entry.Get("RegistryName")),file.Text(entry.Get("Info")),
                    file.Dictionary(entry.Get("DestOutputProfile"))?.Stream != null,
                    file.Dictionary(entry.Get("DestOutputProfileRef")) != null,
                    (file.Dictionary(entry.Get("SpectralData"))?.Keys.Order(StringComparer.Ordinal).ToList() ?? []).AsReadOnly()));
            }
            return result.AsReadOnly();
        }

        public PdfColorProfile OutputIntentProfile(int page, int index)
        {
            if (file.IntentProfile(IntentAt(page,index)) is not { } bytes)
                throw new InvalidDataException("The selected output intent has no usable local profile.");
            return new(bytes);
        }

        // 10.8.3. Discover a local process condition without changing the
        // caller's selected display profile or resolving any external URL.
        internal (PdfColorProfile? Profile, int? Index, string[] Names) SimulationCondition(int page)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            var owner = Page(page).Page;
            var intents = file.Array(file.Resolve(owner.Get("OutputIntents")) ?? file.Catalog.Get("OutputIntents"));
            if (intents.Length > 4096) throw new InvalidDataException("Output intent count limit.");
            string[] names = [];
            int? preferred = null;
            long budget = 128L << 20;
            for (int i = 0; i < intents.Length; i++)
            {
                if (file.Dictionary(intents[i]) is not { Stream:null } entry) continue;
                var descriptor = file.Dictionary(entry.Get("DestOutputProfileRef"));
                var list = file.Array(descriptor?.Get("ColorantTable"));
                if (list.Length > 32) throw new InvalidDataException("Process colourant count limit.");
                string[] table = list.Select(k => file.Name(k)).ToArray();
                if (preferred == null && table.Length == 4 &&
                    (file.Resolve(descriptor?.Get("ProfileCS")) is not byte[] space || space.AsSpan().SequenceEqual("CMYK"u8)))
                {
                    preferred = i;
                    names = table;
                }
                if (file.IntentProfile(entry) is not { } raw) continue;
                if ((budget -= raw.Length) < 0) throw new InvalidDataException("Process profile size limit.");
                if (raw.Length >= 132 && raw.AsSpan(16,4).SequenceEqual("CMYK"u8))
                    return (new PdfColorProfile(raw),i,table);
            }
            return (null,preferred,names);
        }

        void ValidateIntents(PdfDiagnostics issues)
        {
            var saved = issues.Page;
            try
            {
                HashSet<Dict> seen = [];
                int budget = 1_000_000;
                file.ValidateOutputIntents(file.Catalog,seen,ref budget);
                for (int page = 1; page <= PageCount; page++)
                {
                    issues.Cancellation.ThrowIfCancellationRequested();
                    issues.Page = page;
                    file.ValidateOutputIntents(Page(page).Page,seen,ref budget);
                }
            }
            finally { issues.Page = saved; }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly Dictionary<Dict,byte[]?> destinationProfiles = [];

        // The formats of CheckSum and the profile ID differ. Only compare
        // raw decoded file bytes for a file-specification checksum.
        internal byte[]? IntentProfile(Dict intent)
        {
            if (suppliedProfiles.TryGetValue(intent,out var supplied)) return supplied;
            if (destinationProfiles.TryGetValue(intent,out var bytes)) return bytes;
            if (destinationProfiles.Count > 8192) throw new InvalidDataException("Output intent cache limit.");
            if (Dictionary(intent.Get("DestOutputProfile")) is { Stream: not null } local)
                return destinationProfiles[intent] = Decode(local);
            if (Dictionary(intent.Get("DestOutputProfileRef")) is not { } descriptor)
                return destinationProfiles[intent] = null;
            void Error(string rule, string message) => ContentViolation("14.11.5","intent."+rule,message,intent.Number);
            var locations = Array(descriptor.Get("URLs"));
            if (locations.Length > 1024) throw new InvalidDataException("Output profile location limit.");
            byte[]? result = null;
            long budget = 128L << 20;
            foreach (var item in locations)
            {
                ValidationToken.ThrowIfCancellationRequested();
                var file = Dictionary(item);
                var ef = Dictionary(file?.Get("EF"));
                if (ef == null) continue;
                if (Dictionary(ef.Get("UF") ?? ef.Get("F")) is not { Stream: not null } embedded ||
                    embedded.OpenEmbedded != null || embedded.Get("F") != null) continue;
                byte[] candidate = Decode(embedded);
                if ((budget -= candidate.Length) < 0) throw new InvalidDataException("Output profile size limit.");
                if (candidate.Length < 132 || !candidate.AsSpan(36,4).SequenceEqual("acsp"u8))
                {
                    Error("embedded","Referenced file is not an ICC profile.");
                    continue;
                }
                if (CheckProfileReference(descriptor,candidate,(field,message)=>Error(field switch
                    { "ColorantTable"=>"order", "ProfileName"=>"name", _=>"mismatch" },message))) result??=candidate;
            }
            return destinationProfiles[intent] = result;
        }

        internal bool CheckProfileReference(Dict descriptor,ReadOnlySpan<byte> candidate,Action<string,string> error)
        {
            bool valid=true;
            void Match(string key,ReadOnlySpan<byte> expected)
            {
                if (Resolve(descriptor.Get(key)) is not { } value) return;
                if (value is byte[] data && expected.SequenceEqual(data)) return;
                valid=false;
                error(key,key+" differs from the ICC file.");
            }
            Match("ICCVersion",candidate.Slice(8,4));
            Match("ProfileCS",candidate.Slice(16,4));
            if (descriptor.Get("CheckSum")!=null) Match("CheckSum",MD5.HashData(candidate));
            if (Resolve(descriptor.Get("ColorantTable")) is { } colors &&
                (colors is not object?[] names || !CheckColorantNames(candidate,names)))
            {
                valid=false;
                error("ColorantTable","The colourant list differs from the ICC profile table.");
            }
            if (Resolve(descriptor.Get("ProfileName")) is { } label &&
                (label is not byte[] data || !ProfileDescription(candidate,Text(data))))
            {
                valid=false;
                error("ProfileName","The profile name does not match an ICC description.");
            }
            return valid;
        }

        bool CheckColorantNames(ReadOnlySpan<byte> bytes, object?[] names)
        {
            static uint Word(ReadOnlySpan<byte> b,int i) => BinaryPrimitives.ReadUInt32BigEndian(b[i..]);
            uint count = Word(bytes,128);
            if (count > 4096 || count > (bytes.Length-132)/12) return false;
            for (int i = 0; i < count; i++)
            {
                int at = 132+12*i;
                if (!bytes.Slice(at,4).SequenceEqual("clrt"u8)) continue;
                uint offset = Word(bytes,at+4), size = Word(bytes,at+8);
                if (offset > bytes.Length || size > bytes.Length-offset || size < 12L+38L*names.Length) return false;
                var table = bytes.Slice((int)offset,(int)size);
                if (!table.StartsWith("clrt"u8) || Word(table,8) != names.Length) return false;
                for (int j = 0; j < names.Length; j++)
                {
                    var value = table.Slice(12+38*j,32);
                    int n = value.IndexOf((byte)0);
                    if (n < 0 || value[..n].ContainsAnyInRange((byte)128,byte.MaxValue) ||
                        Resolve(names[j]) is not string component || Encoding.ASCII.GetString(value[..n])!=component)
                        return false;
                }
                return true;
            }
            return false;
        }


        internal void ValidateOutputIntents(Dict owner, HashSet<Dict> seen, ref int budget)
        {
            if (Resolve(owner.Get("OutputIntents")) is not { } raw) return;
            if (raw is not object?[] items)
            {
                ContentViolation("14.11.5","intent.array","Expected an array of output intents.",owner.Number);
                return;
            }
            foreach (var value in items)
            {
                ValidationToken.ThrowIfCancellationRequested();
                if (--budget < 0) throw new InvalidDataException("Output intent validation limit.");
                if (Dictionary(value) is not { Stream: null } item)
                {
                    ContentViolation("14.11.5","intent.item","Expected an output intent dictionary.",owner.Number);
                    continue;
                }
                if (!seen.Add(item)) continue;
                void Error(string rule,string message) => ContentViolation("14.11.5","intent."+rule,message,item.Number ?? owner.Number);
                object? Get(string key) => Resolve(item.Get(key));
                if (Get("Type") is not (null or "OutputIntent") || Get("S") is not string { Length: >0 })
                    Error("type","Expected an output intent subtype and a valid Type.");
                if (Get("S") is not ("GTS_PDFX" or "GTS_PDFA1" or "ISO_PDFE1")) continue;
                foreach (string key in new[] {"OutputCondition","RegistryName","Info"})
                    if (Get(key) is byte[] text) CheckedText(text,owner:item.Number);
                    else if (Get(key)!=null) Error("text",key+" must be a text string.");
                if (Get("OutputConditionIdentifier") is not byte[] identifier ||
                    string.IsNullOrWhiteSpace(CheckedText(identifier,owner:item.Number)))
                    Error("condition","Expected the output condition identifier.");
                if (Text(item.Get("OutputConditionIdentifier")) == "Custom" &&
                    (Get("Info") is not byte[] label || string.IsNullOrWhiteSpace(Text(label)) ||
                        Get("DestOutputProfile") is not Dict { Stream: not null }))
                    Error("custom","Custom production requires Info and a destination profile.");
                if (Get("DestOutputProfile") is not (null or Dict { Stream: not null }))
                    Error("profile","Expected an ICC profile stream.");
                foreach (string key in new[] {"DestOutputProfileRef","MixingHints","SpectralData"})
                {
                    if (Get(key) == null) continue;
                    if (Version != "2.0") Error("edition",key+" requires PDF 2.0.");
                    if (Get(key) is not Dict { Stream:null }) Error("dictionary",key+" must be a dictionary.");
                }
                if (Get("DestOutputProfileRef") is Dict info)
                {
                    foreach (string name in new[] {"CheckSum","ICCVersion","ProfileCS"})
                        if (Resolve(info.Get(name)) is { } rawField &&
                            (rawField is not byte[] field || field.Length != (name == "CheckSum" ? 16 : 4)))
                            Error("descriptor","Invalid binary field "+name+" in the profile reference.");
                    if (Resolve(info.Get("ColorantTable")) is { } ct &&
                        (ct is not object?[] names || names.Any(n => Resolve(n) is not string)))
                        Error("colorants","Expected an array of colourant names.");
                    if (Resolve(info.Get("ProfileName")) is byte[] nameBytes) CheckedText(nameBytes,owner:info.Number);
                    else if (Resolve(info.Get("ProfileName"))!=null) Error("descriptor","Expected a profile name text string.");
                    if (Resolve(info.Get("URLs")) is { } paths)
                    {
                        // EC3 issue 482. An embedded stream alone cannot
                        // replace the required URL file specification.
                        bool Location(object? n)=>Dictionary(n) is { Stream:null } spec &&
                            Resolve(spec.Get("FS")) is "URL" && Resolve(spec.Get("F")) is byte[] url && IsFileUrl(url);
                        if (paths is not object?[] { Length:>0 } urls || urls.Any(n=>!Location(n)))
                            Error("location","Profile locations require URL specifications with an escaped ASCII address in F.");
                    }
                }
                if (IntentProfile(item) is { } bytes)
                {
                    if (bytes.Length < 132 || !bytes.AsSpan(36,4).SequenceEqual("acsp"u8))
                        Error("profile","Missing ICC profile header.");
                    else if (Get("DestOutputProfile") is Dict profile)
                    {
                        var signature = Encoding.ASCII.GetString(bytes,16,4);
                        int channels = signature switch { "GRAY" => 1,"RGB " or "Lab " => 3,"CMYK" => 4,_ => 0 };
                        var n = Resolve(profile.Get("N"));
                        if (channels == 0 || !IsInteger(n) || n is not double count || channels != count)
                            Error("channels","Destination profile channels disagree with N.");
                    }
                }
                var hints = Dictionary(item.Get("MixingHints"));
                var solid=Resolve(hints?.Get("Solidities"));
                var order=Resolve(hints?.Get("PrintingOrder"));
                if (Resolve(hints?.Get("DotGain"))!=null) Error("gain","Output intent mixing hints cannot specify dot gain.");
                if (solid!=null && (solid is not Dict { Stream:null } map || order==null ||
                        map.Values.Any(v=>Resolve(v) is not (null or double and >=0 and <=1))) ||
                    order!=null && (order is not object?[] list || list.Any(k=>Resolve(k) is not string)))
                    Error("solidity","Expected valid solidities and a printing order of names.");
                if (Get("SpectralData") is Dict spectra)
                    foreach (var (ink, descriptors) in spectra)
                    {
                        if (--budget < 0) throw new InvalidDataException("Spectral dictionary limit.");
                        if (solid is Dict dictionary && Resolve(dictionary.Get(ink))!=null) Error("conflict","An ink cannot have both spectral data and solidity.");
                        if (Dictionary(descriptors) is not { Stream: not null } stream || SpotSpectrum(stream,ink,ValidationToken)==null)
                            Error("spectral","Expected a unique matching spot ink with resolvable CxF/X-4 spectral measurements.");
                    }
            }
        }
    }
}
