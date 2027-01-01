using System.Globalization;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // A plan over all of the file. The declared size of a damaged file can be
    // smaller than the numbers its objects really have.
    internal ObjectPlan CreateWholePlan()
    {
        int first = index.Count == 0 ? 1 : index.Keys.Max()+1;
        if (trailer.Get("Size") is double size && size > first && size <= 2_000_000) first = (int)size;
        return new(Math.Max(1,first),whole:true);
    }

    // 7.5.2 to 7.5.8. Write a document into a new file with one body, one
    // directory and one trailer: every object that is reachable from the
    // catalog or from Info, with its stored bytes. What earlier revisions or
    // a deletion left behind is not reachable and does not get into the file.
    internal sealed partial class WholeFile
    {
        readonly PdfFile file;
        readonly ObjectPlan plan;
        readonly PlannedObjects objects;
        readonly FreeSlate.PdfSaveOptions options;
        readonly CancellationToken token;
        readonly string version;
        readonly bool keepProtection;
        readonly Reference root;
        readonly Reference? info;
        readonly List<Reference> pages = [];
        readonly HashSet<Reference> pageTree = [];
        readonly Dictionary<Reference,int> numbers = [];
        readonly Dictionary<Reference,Reference?> targets = [];
        int remaining = 20_000_000;

        /// <param name="numbered">Learns which number each object has in the new file.</param>
        internal static byte[] Write(PdfFile file,ObjectPlan? plan,FreeSlate.PdfSaveOptions options,CancellationToken token,Action<Func<Reference,Reference?>>? numbered = null)
        {
            var whole = new WholeFile(file,plan ?? file.CreateWholePlan(),options,token);
            byte[] result = whole.Run();
            numbered?.Invoke(r => whole.Target(r) is { } target && whole.numbers.TryGetValue(target,out int number) ? new Reference(number,0) : null);
            return result;
        }

        WholeFile(PdfFile file,ObjectPlan plan,FreeSlate.PdfSaveOptions options,CancellationToken token)
        {
            if (file.preview) throw new InvalidDataException("A complete copy requires the complete file.");
            if (!file.VersionCompatibility.Supported)
                throw new NotSupportedException("Cannot rewrite a document with an unsupported PDF version.");
            (this.file,this.plan,this.options,this.token) = (file,plan,options,token);
            objects = new(file,plan);
            keepProtection = options.Protection == null && file.security != null;
            if (file.security?.PrivateHandler == true)
                throw new NotSupportedException("A private decryption handler cannot authorize a complete copy.");
            root = Indirect(file.trailer.Get("Root"),"Missing PDF catalog.");
            info = plan.Anonymous ? null : plan.NewInfo ?? (file.Info is { Stream:null } ? Indirect(file.trailer.Get("Info"),"Invalid PDF Info entry.") : null);
            version = Edition();
        }

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF object graph limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        // The catalog and Info shall be indirect. A repaired file can hold them in the trailer.
        Reference Indirect(object? raw,string message)
        {
            if (raw is Reference r && objects.Dictionary(r) is { Stream:null }) return objects.Final(r);
            return raw is Dict { Stream:null } direct ? plan.Add(ObjectPlan.Copy(direct)) : throw new InvalidDataException(message);
        }

        // The header states the version from now on. Only what is written into
        // this file, never the options alone, can raise it.
        string Edition()
        {
            if (options.Archive) return "1.7";
            string edition = file.Version;
            void Raise(string? wanted)
            {
                if (wanted != null && string.CompareOrdinal(wanted,edition) > 0) edition = wanted;
            }
            if (objects.Name(objects.Dictionary(root)!.Get("Version")) is { Length:>0 } declared && IsVersion(declared)) Raise(declared);
            if (options.Version is { } requested)
            {
                if (requested is not ("1.4" or "1.5" or "1.6" or "1.7" or "2.0"))
                    throw new ArgumentException("Expected a PDF version from 1.4 to 1.7 or 2.0.",nameof(options));
                if (string.CompareOrdinal(requested,edition) < 0)
                    throw new ArgumentException("A copy cannot declare a lower version than its document.",nameof(options));
                Raise(requested);
            }
            if (options.CompressObjects == true) Raise("1.5");
            // 7.6.3. AES-128 is a feature of PDF 1.6.
            return options.Protection is { Protects:true } protection ? protection.Edition(edition) : edition;
        }

        sealed class Branch(Reference id,object?[] kids)
        {
            internal readonly Reference Id = id;
            internal readonly object?[] Kids = kids;
            internal object?[]? Settled;
            internal int Next, Count;
        }

        // 7.7.3. Follow the page tree as planned. Correct what a reader otherwise
        // has to guess in a damaged file: a missing type, a wrong parent or count,
        // and nodes or annotations stored inside their owner.
        void SettlePages()
        {
            var catalog = objects.Dictionary(root)!;
            if (objects.Name(catalog.Get("Type")) != "Catalog") objects.Set(root,"Type","Catalog");
            var path = new Stack<Branch>();
            var top = Indirect(objects.Dictionary(root)!.Get("Pages"),"Missing PDF page tree.");
            if (objects.Dictionary(root)!.Get("Pages") is not Reference) objects.Set(root,"Pages",top);
            Enter(top,null);
            while (path.TryPeek(out var branch))
            {
                Charge();
                if (branch.Next == branch.Kids.Length)
                {
                    path.Pop();
                    var node = objects.Dictionary(branch.Id)!;
                    if (branch.Settled != null) objects.Set(branch.Id,"Kids",branch.Settled);
                    if (objects.Number(node.Get("Count")) != branch.Count) objects.Set(branch.Id,"Count",branch.Count);
                    if (path.TryPeek(out var above)) above.Count += branch.Count;
                    continue;
                }
                int at = branch.Next++;
                Reference child;
                if (branch.Kids[at] is Reference r) child = objects.Final(r);
                else
                {
                    child = Indirect(branch.Kids[at],"Missing page tree node.");
                    (branch.Settled ??= [..branch.Kids])[at] = child;
                }
                Enter(child,branch);
            }
            if (pages.Count == 0) throw new InvalidDataException("PDF contains no pages.");

            void Enter(Reference id,Branch? parent)
            {
                var node = objects.Dictionary(id) ?? throw new InvalidDataException("Missing page tree node.");
                if (!pageTree.Add(id) || pageTree.Count > 500_000)
                    throw new InvalidDataException("Cycle, duplicate or limit in the PDF page tree.");
                if (parent != null && (node.Get("Parent") is not Reference p || objects.Final(p) != parent.Id))
                    objects.Set(id,"Parent",parent.Id);
                var kids = objects.Resolve(node.Get("Kids"));
                if (kids != null || objects.Name(node.Get("Type")) == "Pages")
                {
                    if (objects.Name(node.Get("Type")) != "Pages") objects.Set(id,"Type","Pages");
                    path.Push(new(id,kids as object?[] ?? []));
                    return;
                }
                if (objects.Name(node.Get("Type")) != "Page") objects.Set(id,"Type","Page");
                pages.Add(id);
                if (parent != null) parent.Count++;
                SettleAnnotations(id);
            }
        }

        void SettleAnnotations(Reference page)
        {
            var items = objects.Array(objects.Dictionary(page)!.Get("Annots"));
            if (items.All(i => i is Reference && objects.Resolve(i) != null)) return;
            var next = new List<object?>();
            foreach (var item in items)
            {
                Charge();
                if (objects.Resolve(item) is Dict { Stream:null } note) next.Add(item is Reference ? item : plan.Add(ObjectPlan.Copy(note)));
            }
            objects.Set(page,"Annots",next.Count == 0 ? null : next.ToArray());
        }

        // A page that is not in the tree can still be named somewhere, by a link
        // or a bookmark. Following such a reference would bring back a page that
        // was deleted, with all that stood on it.
        Reference? Target(Reference r)
        {
            if (targets.TryGetValue(r,out var known)) return known;
            Reference? result = null;
            var final = objects.Final(r);
            var value = objects.Resolve(final);
            if (value != null && !(value is Dict { Stream:null } d && d.Get("Type") is "Page" or "Pages" && !pageTree.Contains(final)))
                result = final;
            return targets[r] = result;
        }

        void Mark()
        {
            var pending = new Queue<Reference>();
            void Follow(object? value,int depth)
            {
                Charge();
                if (depth > 80) throw new InvalidDataException("PDF nesting limit.");
                switch (value)
                {
                    case Reference r:
                        if (Target(r) is { } target && numbers.TryAdd(target,0)) pending.Enqueue(target);
                        break;
                    case object?[] items:
                        foreach (var item in items) Follow(item,depth+1);
                        break;
                    case Dict d:
                        foreach (var (key,item) in d)
                            if (key != "Length" || d.Stream == null) Follow(item,depth+1);
                        break;
                }
            }
            Follow(root,0);
            if (info is { } properties) Follow(properties,0);
            while (pending.TryDequeue(out var next)) Follow(objects.Resolve(next),0);
            // Keep the order of the objects in the source. It keeps the parts of
            // a page together, and equal documents give equal copies.
            int number = 1;
            foreach (var r in numbers.Keys.OrderBy(k => k.Id).ToArray()) numbers[r] = number++;
        }

        Reference? Mapped(Reference r) => Target(r) is { } target ? new Reference(numbers[target],0) : null;

        object? Convert(object? value)
        {
            switch (value)
            {
                case Reference r: return Mapped(r) is { } target ? target : null;
                case Keyword: return null;
                case object?[] items: return System.Array.ConvertAll(items,Convert);
                case Dict source:
                    var copy = new Dict { Stream = source.Stream };
                    foreach (var (key,item) in source)
                        if ((key != "Length" || source.Stream == null) && Convert(item) is { } kept) copy.Add(key,kept);
                    return copy;
                default: return value;
            }
        }

        object? ConvertObject(Reference r)
        {
            var source = objects.Resolve(r);
            if (source is not Dict { Stream:not null } stream) return Convert(source);
            if (stream.OpenEmbedded != null || stream.OpenPrivateEmbedded != null)
                throw new NotSupportedException("An attachment protected for other recipients cannot be copied.");
            var copy = (Dict)Convert(stream)!;
            if (keepProtection) (copy.ExplicitCryptFilter,copy.ClearMetadata) = (stream.ExplicitCryptFilter,stream.ClearMetadata);
            else if (stream.CryptProcessed || objects.Resolve(stream.Get("Filter")) is "Crypt") WithoutCryptFilter(copy,stream);
            if (options.CompressStreams) Compress(copy,stream);
            return copy;
        }

        // 7.4.10. The filter only selects a key of the old file. The bytes in
        // memory are decrypted already.
        void WithoutCryptFilter(Dict copy,Dict source)
        {
            var filters = objects.Resolve(source.Get("Filter")) as object?[] ?? [source.Get("Filter")];
            if (filters.Length == 0 || objects.Name(filters[0]) != "Crypt") return;
            var parameters = objects.Resolve(source.Get("DecodeParms")) as object?[] ?? [];
            SetFilters(copy,filters[1..].Select(Convert).ToArray(),parameters.Skip(1).Select(Convert).ToArray());
        }

        internal static void SetFilters(Dict stream,object?[] filters,object?[] parameters)
        {
            stream.Remove("Filter");
            stream.Remove("DecodeParms");
            if (filters.Length == 0) return;
            stream["Filter"] = filters.Length == 1 ? filters[0] : filters;
            if (!parameters.Any(p => p != null)) return;
            stream["DecodeParms"] = filters.Length == 1 ? parameters[0] : parameters;
        }

        byte[] Run()
        {
            SettlePages();
            Mark();
            var output = new ObjectPlan(1,whole:true);
            foreach (var r in numbers.Keys.OrderBy(k => k.Id)) output.Add(ConvertObject(r));
            var top = Mapped(root)!.Value;
            var catalog = (Dict)output.Added[top.Id-1]!;
            if (catalog.Get("Version") is string declared && (options.Archive || string.CompareOrdinal(declared,version) <= 0)) catalog.Remove("Version");
            if (options.Protection?.IsExtension(version) == true) DeclareStrongKeys(catalog);
            var properties = info is { } i ? Mapped(i) : null;
            if (options.MergeDuplicates) (output,top,properties) = MergeEqual(output,top,properties);

            // 14.4. The permanent identifier belongs to the document, the
            // changing one to these bytes. An old password key depends on the
            // former: where it is missing, an empty one gives the same key.
            var identifiers = plan.Anonymous && !keepProtection ? [] : file.FileId();
            byte[]? permanent = identifiers.FirstOrDefault() as byte[];
            byte[] result = [];
            if (keepProtection)
            {
                var settings = Settings();
                permanent ??= file.Name(settings.Get("Filter")) == "Standard" && file.Num(settings.Get("R")) < 5 ? [] : RandomNumberGenerator.GetBytes(16);
                Finish(file.security!.For(file,settings),settings);
            }
            else if (options.Protection is { Protects:true } protection)
            {
                if (permanent is not { Length:>=16 }) permanent = RandomNumberGenerator.GetBytes(16);
                protection.Create(file,permanent,version,token,Finish);
            }
            else
            {
                if (permanent?.Length == 0) permanent = null;
                Finish(null,null);
            }
            return result;

            void Finish(Security? security,Dict? settings)
            {
                result = Serialize(output,top,properties,permanent,security,settings);
                Check(result,security);
            }
        }

        // The trailer refers to these parameters. They are never encrypted, so
        // hold them without any references into the encrypted objects.
        Dict Settings()
        {
            object? Direct(object? value,int depth)
            {
                Charge();
                if (depth > 16) throw new InvalidDataException("Invalid PDF encryption dictionary.");
                return file.Resolve(value) switch
                {
                    object?[] items => items.Select(i => Direct(i,depth+1)).ToArray(),
                    Dict { Stream:null } d => Copy(d,depth),
                    Dict => throw new InvalidDataException("Invalid PDF encryption dictionary."),
                    var scalar => scalar
                };
            }
            Dict Copy(Dict source,int depth)
            {
                var result = new Dict();
                foreach (var (key,value) in source)
                    if (Direct(value,depth+1) is { } item) result.Add(key,item);
                return result;
            }
            return Copy(file.Dictionary(file.trailer.Get("Encrypt"))!,0);
        }

        byte[] Serialize(ObjectPlan output,Reference top,Reference? properties,byte[]? permanent,Security? security,Dict? settings)
        {
            bool stream = string.CompareOrdinal(version,"1.5") >= 0 &&
                (options.CompressObjects ?? (file.lastTableTrailer < 0 || file.index.Values.Any(a => a.Container != 0)));
            var packed = stream && security?.SameObjectProtection != false ? new ObjectStreamWriter(output,token) : null;
            int count = output.Size;
            int? protection = settings == null ? null : count++;
            int? directory = stream ? count++ : null;
            using var buffer = new MemoryStream();
            var writer = new ValueWriter(buffer,whole:true);
            void Ascii(FormattableString s) => writer.Ascii(s.ToString(CultureInfo.InvariantCulture));
            Ascii($"%PDF-{version}\n%");
            buffer.Write([0xd3,0xeb,0xe9,0xe1,10]);
            var offsets = new int[count];
            void Begin(int id)
            {
                token.ThrowIfCancellationRequested();
                offsets[id] = checked((int)buffer.Length);
                Ascii($"{id} 0 obj\n");
            }
            for (int id = 1; id < output.Size; id++)
            {
                if (packed?.Locations.ContainsKey(id) == true) continue;
                Begin(id);
                var r = new Reference(id,0);
                var value = output.Added[id-1];
                if (security == null) ObjectPlan.WriteObject(buffer,value,whole:true);
                // 7.6.1. F replaces the local bytes, which are not encrypted then.
                else ObjectPlan.WriteObject(buffer,value,b => security.EncryptString(b,r),b =>
                    value is not Dict d || d.Get("F") != null ? b : security.EncryptStream(b,r,d.ExplicitCryptFilter,
                        d.ClearMetadata,d.Get("Type") is "EmbeddedFile"),whole:true);
            }
            if (protection is int number)
            {
                Begin(number);
                ObjectPlan.WriteObject(buffer,settings,whole:true);
            }
            int start = checked((int)buffer.Length);
            var trailer = new Dict { ["Size"] = count, ["Root"] = top };
            if (properties is { } r2) trailer["Info"] = r2;
            if (protection is int id2) trailer["Encrypt"] = new Reference(id2,0);
            // Without a protection the same document gives the same bytes.
            byte[] changing = SHA256.HashData(buffer.GetBuffer().AsSpan(0,(int)buffer.Length))[..16];
            trailer["ID"] = new object[] { permanent ?? changing,changing };
            if (directory is int self)
            {
                Begin(self);
                var rows = new byte[checked(count*7)];
                ObjectStreamWriter.Record(rows,0,0,65535);
                for (int id = 1; id < count; id++)
                {
                    var row = rows.AsSpan(7*id,7);
                    if (packed?.Locations.TryGetValue(id,out var slot) == true) ObjectStreamWriter.Record(row,2,slot.Container,slot.Slot);
                    else ObjectStreamWriter.Record(row,1,offsets[id],0);
                }
                trailer["Type"] = "XRef";
                trailer["W"] = new object[] { 1,4,2 };
                trailer["Filter"] = "FlateDecode";
                var data = Deflated(rows);
                trailer["Length"] = data.Length;
                var seal = Trailer();
                buffer.Write("\nstream\n"u8);
                buffer.Write(data);
                Ascii($"\nendstream\nendobj\nstartxref\n{start}\n%%EOF\n");
                file.SealMac(buffer,seal,complete:true);
            }
            else
            {
                Ascii($"xref\n0 {count}\n0000000000 65535 f \n");
                for (int id = 1; id < count; id++) Ascii($"{offsets[id]:D10} 00000 n \n");
                writer.Ascii("trailer\n");
                var seal = Trailer();
                Ascii($"\nstartxref\n{start}\n%%EOF\n");
                file.SealMac(buffer,seal,complete:true);
            }
            token.ThrowIfCancellationRequested();
            return buffer.ToArray();

            (int,int,int) Trailer()
            {
                writer.Ascii("<<");
                writer.Entries(trailer);
                // ISO/TS 32004. The integrity code covers this file alone.
                var positions = security != null && keepProtection ? file.ReserveMac(buffer) : default;
                writer.Ascii("\n>>");
                return positions;
            }
        }

        // The keys of 256 bits came with an extension of PDF 1.7 before they
        // became a part of PDF 2.0. 7.12 asks for a declaration in the catalog.
        static void DeclareStrongKeys(Dict catalog)
        {
            var known = catalog.Get("Extensions") as Dict;
            if ((known?.Get("ADBE") as Dict)?.Get("ExtensionLevel") is double and >= 8) return;
            var extensions = ObjectPlan.Copy(known);
            extensions["ADBE"] = new Dict { ["BaseVersion"] = "1.7", ["ExtensionLevel"] = 8 };
            catalog["Extensions"] = extensions;
        }

        // Read the new file before anybody receives it: its directory has to
        // lead to the same number of pages without any repair.
        void Check(byte[] bytes,Security? security)
        {
            var copy = new PdfFile(bytes,null,null,verifyPriorMacs:false,authorized:security);
            int found = 0;
            copy.WalkPageTree(copy.Catalog.Get("Pages"),0,(_,_,_,kids,_) => { if (kids == null) found++; return 0; });
            if (copy.RebuiltIndex || copy.Version != version || copy.Revisions.Count != 1 || found != pages.Count ||
                copy.Warnings.Except(file.Warnings).Any())
                throw new InvalidDataException("Unable to verify the complete PDF copy.");
        }
    }
}
