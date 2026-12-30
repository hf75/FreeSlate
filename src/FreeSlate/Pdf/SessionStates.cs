using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // The most earlier saves a file can have so that it can be continued. A session makes one with each step.
        const int LongHistory = 100;

        // 7.5.6. Whether another revision can follow the bytes of this file.
        internal bool CanAppend => security?.PrivateHandler != true && VersionCompatibility.Supported && !preview &&
            headerPosition == 0 && (enclosing == null || Version == "2.0") && !inconsistentHistory && Revisions.Count != 0 &&
            visited.Count < 128 && Revisions.All(r => r.Size.HasValue && r.ByteLength.HasValue) && Revisions[^1].ByteLength == data.Length &&
            (security == null || trailer.Get("ID") != null && trailer.Get("Encrypt") != null) &&
            trailer.Get("Root") is Reference && trailer.Get("Size") is double count && count == index.Keys.Max()+1L && count <= 1_500_000 &&
            (trailer.Get("ID") == null || Array(trailer.Get("ID")) is [var first,var second] && Resolve(first) is byte[] { Length:<=65535 } permanent &&
                Resolve(second) is byte[] && (Version != "2.0" || permanent.Length >= 16));

        internal bool HasLongHistory => visited.Count >= LongHistory;

        // The same document in other bytes, with the authorization this one has.
        internal PdfFile With(byte[] bytes) =>
            new(bytes,null,null,verifyPriorMacs:false,external:external,authorized:security) { ReadingPolicy = ReadingPolicy };

        // All that a later state of this file says otherwise, as one plan on this one. Both number their objects alike.
        internal ObjectPlan Difference(PdfFile later)
        {
            var plan = CreatePlan();
            foreach (var (id,now) in later.index.OrderBy(p => p.Key))
            {
                if (id >= plan.First || id == 0) continue;
                bool had = index.TryGetValue(id,out var before) && before.Offset >= 0;
                if (now.Offset < 0)
                {
                    if (had) plan.Redefined[new(id,before.Generation)] = null;
                    continue;
                }
                if (before == now) continue;
                var value = later.Resolve(new Reference(id,now.Generation));
                if (had && before.Generation == now.Generation) plan.Redefined[new(id,now.Generation)] = value;
                // A number that was free before has got a new object.
                else if (!had && value is Dict { Stream:null } reused) plan.Reused[new(id,now.Generation)] = reused;
                else throw new NotSupportedException("The changes cannot be written as one revision.");
            }
            // What one step has added and a later one has given up again is left out, as is the directory of each step.
            var added = new object?[Math.Max(0,later.index.Keys.Max()+1-plan.First)];
            for (int i = 0; i < added.Length; i++)
                if (later.index.TryGetValue(plan.First+i,out var place) && place.Offset >= 0) added[i] = later.Resolve(new Reference(plan.First+i,place.Generation));
            var numbers = new int[added.Length];
            // 7.5.5. The document can have got properties for the first time. Only the end of the file knows where they are.
            Reference? info = later.InfoEntry is Reference named && named.Id >= plan.First ? named : null;
            var todo = new Stack<object?>(plan.Redefined.Values.Concat(plan.Reused.Values).Append(info));
            while (todo.TryPop(out var value))
                switch (value)
                {
                    case Reference r when r.Id >= plan.First && r.Id-plan.First < added.Length:
                        if (numbers[r.Id-plan.First]++ == 0) todo.Push(added[r.Id-plan.First]);
                        break;
                    case object?[] items: foreach (var item in items) todo.Push(item); break;
                    case Dict d: foreach (var item in d.Values) todo.Push(item); break;
                }
            int number = plan.First;
            for (int i = 0; i < added.Length; i++) numbers[i] = numbers[i] == 0 ? 0 : number++;
            if (number == plan.First+added.Length)
            {
                foreach (var value in added) plan.Add(value);
                plan.NewInfo = info;
            }
            else
            {
                for (int i = 0; i < added.Length; i++) if (numbers[i] != 0) plan.Add(Moved(added[i]));
                foreach (var (r,value) in plan.Redefined.ToArray()) plan.Redefined[r] = Moved(value);
                foreach (var (r,value) in plan.Reused.ToArray()) plan.Reused[r] = (Dict)Moved(value)!;
                plan.NewInfo = Moved(info) as Reference?;
            }
            return plan;

            object? Moved(object? value)
            {
                switch (value)
                {
                    case Reference r when r.Id >= plan.First && r.Id-plan.First < added.Length: return new Reference(numbers[r.Id-plan.First],0);
                    case object?[] items: return System.Array.ConvertAll(items,Moved);
                    case Dict d:
                        var copy = new Dict { Stream = d.Stream,ExplicitCryptFilter = d.ExplicitCryptFilter,ClearMetadata = d.ClearMetadata };
                        foreach (var (key,item) in d) copy.Add(key,Moved(item));
                        return copy;
                    default: return value;
                }
            }
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        internal PdfFile Source => file;

        /// <summary>The fonts that the steps so far have embedded.</summary>
        internal WrittenFonts Written { get; private init; } = new();

        // In a signed document everything that was there stays as it is.
        Typesetter Setter(ObjectPlan plan) => new(new(file,plan),IsSigned ? null : Written);

        // An editing session needs every page and annotation as an object that it can change, and a complete history.
        internal bool CanContinue => file.CanAppend && pages.All(p => p.Page.Number != null &&
            file.Array(p.Page.Get("Annots")).All(a => a is Reference));

        // The document and one revision behind it that gives every annotation an object of its own. Null if none lacks one.
        internal byte[]? WithOwnAnnotations(CancellationToken token)
        {
            if (!file.CanAppend || pages.Any(p => p.Page.Number == null)) return null;
            var plan = file.CreatePlan();
            var objects = new PdfFile.PlannedObjects(file,plan);
            foreach (var page in pages)
            {
                var items = file.Array(page.Page.Get("Annots"));
                if (items.Any(i => i is Dict { Stream:null }))
                    objects.Set(file.ReferenceTo(page.Page),"Annots",items.Select(i => i is Dict { Stream:null } d ? objects.Add(ObjectPlan.Copy(d)) : i).ToArray());
            }
            return plan.Empty ? null : Appended(plan,token);
        }

        internal bool IsSigned
        {
            get
            {
                _ = DisplayFields;
                return ProtectedHistory;
            }
        }

        // The document as it is after a change, read from the bytes the change made.
        internal PdfDocument Next(byte[] bytes)
        {
            var next = new PdfDocument(file.With(bytes))
            {
                ShadingDpi = ShadingDpi, UseInkMixingHints = UseInkMixingHints, ProofProfile = ProofProfile, Written = Written
            };
            // Earlier saves of an encrypted file cannot be opened again without the password. No change adds a signature to them.
            if (file.IsEncrypted && next.HasPossibleSignedHistory)
                next.checkedChanges = checkedChanges ?? (IsSigned ? null : new("Unsigned",next.Revisions.Count,[],[],[]));
            return next;
        }

        internal byte[] Appended(ObjectPlan plan,CancellationToken token)
        {
            byte[] update = file.RevisionUpdate(DateTime.UtcNow,null,plan,touchInfo:false,token:token);
            var bytes = new byte[checked(file.Source.Length+update.Length)];
            file.Source.Span.CopyTo(bytes);
            update.CopyTo(bytes,file.Source.Length);
            return bytes;
        }

        // The bytes the changes began with and one revision behind them that makes them all.
        internal byte[] SingleRevision(ReadOnlyMemory<byte> before,CancellationToken token)
        {
            using var start = Next(before.ToArray());
            var plan = start.file.Difference(file);
            if (plan.Empty) return before.ToArray();
            var utc = DateTime.UtcNow;
            // Signed permissions cover the form and the annotations, never the dates of the document. They belong to the properties
            // as the steps have left them.
            using var dated = !start.ProtectedHistory && Dated(utc) is { Empty:false } dates ? Next(Appended(dates,token)) : null;
            if (dated != null) plan = start.file.Difference(dated.file);
            byte[] update = start.file.RevisionUpdate(utc,null,plan,touchInfo:!start.ProtectedHistory,token:token);
            var bytes = new byte[checked(before.Length+update.Length)];
            before.Span.CopyTo(bytes);
            update.CopyTo(bytes,before.Length);
            return bytes;
        }

        // A packet that cannot be read keeps its old dates. It must not keep anybody from saving.
        byte[]? Dates(ObjectPlan plan,DateTime utc)
        {
            try { return UpdatePacketDates(utc,plan); }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { return null; }
        }

        /// <summary>The document as a complete new file. If it has been changed, its date of change is now.</summary>
        internal byte[] Rewritten(PdfSaveOptions options,bool changed,CancellationToken token)
        {
            return FullCopy(options,changed ? Dated(DateTime.UtcNow) : null,token);
        }

        // What says when the document has been changed.
        ObjectPlan Dated(DateTime utc)
        {
            var plan = file.CreateWholePlan();
            if (file.Info is { Number:not null } info) plan.Patch(info)["ModDate"] = InfoStamp(utc);
            if (Dates(plan,utc) is { } packet) StorePacket(plan,packet);
            return plan;
        }

        // The same content in new bytes, with a correct directory and without a history.
        internal byte[] Consolidated(ObjectPlan? plan,CancellationToken token)
        {
            plan ??= file.CreateWholePlan();
            return PdfFile.WholeFile.Write(file,plan,new(),token,number => Written.Renumber(new(file,plan),number));
        }
    }
}
