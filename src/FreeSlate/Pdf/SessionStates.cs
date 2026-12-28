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
            int size = later.index.Keys.Max()+1;
            for (int id = plan.First; id < size; id++)
            {
                var value = later.index.TryGetValue(id,out var added) && added.Offset >= 0 ? later.Resolve(new Reference(id,added.Generation)) : null;
                plan.Add(value is Dict { Stream:not null } d && d.Get("Type") is "XRef" ? null : value);
            }
            return plan;
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        internal PdfFile Source => file;

        // An editing session needs every page and annotation as an object that it can change, and a complete history.
        internal bool CanContinue => file.CanAppend && pages.All(p => p.Page.Number != null &&
            file.Array(p.Page.Get("Annots")).All(a => a is Reference));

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
                ShadingDpi = ShadingDpi, UseInkMixingHints = UseInkMixingHints, ProofProfile = ProofProfile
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
            // Signed permissions cover the form and the annotations, never the dates of the document.
            bool dated = !start.ProtectedHistory;
            var packet = dated ? start.Dates(plan) : null;
            byte[] update = start.file.RevisionUpdate(DateTime.UtcNow,packet,plan,touchInfo:dated,token:token);
            var bytes = new byte[checked(before.Length+update.Length)];
            before.Span.CopyTo(bytes);
            update.CopyTo(bytes,before.Length);
            return bytes;
        }

        // A packet that cannot be read keeps its old dates. It must not keep anybody from saving.
        byte[]? Dates(ObjectPlan plan)
        {
            try { return UpdatePacketDates(DateTime.UtcNow,plan); }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { return null; }
        }

        /// <summary>The document as a complete new file. If it has been changed, its date of change is now.</summary>
        internal byte[] Rewritten(PdfSaveOptions options,bool changed,CancellationToken token)
        {
            if (!changed) return FullCopy(options,null,token);
            var plan = file.CreateWholePlan();
            var objects = new PdfFile.PlannedObjects(file,plan);
            var utc = DateTime.UtcNow;
            if (file.Info is { Number:not null } info) plan.Patch(info)["ModDate"] = InfoStamp(utc);
            if (Dates(plan) is { } packet && file.Dictionary(file.Catalog.Get("Metadata")) is { Number:not null,Stream:not null } metadata)
            {
                var patch = plan.Patch(metadata);
                patch.Stream = packet;
                string? filter = metadata.ExplicitCryptFilter ?? (metadata.ClearMetadata && file.NewMetadataClear ? "Identity" : null);
                patch["Filter"] = filter == null ? null : "Crypt";
                patch["DecodeParms"] = filter == null ? null : new Dict { ["Name"] = filter };
                patch["DL"] = null;
            }
            return FullCopy(options,plan,token);
        }

        // The same content in new bytes, with a correct directory and without a history.
        internal byte[] Consolidated(ObjectPlan? plan,CancellationToken token) => PdfFile.WholeFile.Write(file,plan,new(),token);
    }
}
