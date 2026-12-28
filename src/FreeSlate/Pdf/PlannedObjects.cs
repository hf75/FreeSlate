namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // The objects of a file as they stand once a plan has been carried out,
    // without writing and reading the update first. A plan can delete keys,
    // replace arrays, release objects and add new ones.
    internal sealed class PlannedObjects(PdfFile file,ObjectPlan? plan)
    {
        readonly Dictionary<int,Dict> merged = [];

        internal bool IsNew(Reference r) => plan != null && r.Generation == 0 && r.Id >= plan.First && r.Id < plan.Size;

        // The address at the end of a chain of loose objects that only
        // hold another reference. A planned object always stands for itself.
        internal Reference Final(Reference r)
        {
            for (int i = 0; ; i++)
            {
                if (i > 65536) throw new InvalidDataException("Indirect reference chain limit.");
                if (IsNew(r) || plan?.Arrays.ContainsKey(r) == true || plan?.Reused.ContainsKey(r) == true) return r;
                _ = file.Resolve(r);
                if (!file.aliases.TryGetValue(r.Id,out var next)) return r;
                r = next;
            }
        }

        internal object? Resolve(object? value)
        {
            for (int i = 0; value is Reference r; i++)
            {
                if (i > 65536) throw new InvalidDataException("Indirect reference chain limit.");
                value = Stored(Final(r));
            }
            return value;
        }

        object? Stored(Reference r)
        {
            if (plan == null) return file.Resolve(r);
            if (plan.Released.Contains(r)) return null;
            if (IsNew(r)) return plan.Added[r.Id-plan.First];
            if (plan.Arrays.TryGetValue(r,out var items)) return items;
            if (plan.Reused.TryGetValue(r,out var reused)) return reused;
            var value = file.Resolve(r);
            if (value is not Dict source || !plan.Changed.TryGetValue(r.Id,out var patch)) return value;
            if (merged.TryGetValue(r.Id,out var known)) return known;
            return merged[r.Id] = Apply(source,patch);
        }

        // Forget the merged form of an object whose patch has grown since.
        internal void Refresh(Dict owner)
        {
            if (owner.Number is int id) merged.Remove(id);
        }

        static Dict Apply(Dict source,Dict patch)
        {
            var result = new Dict
            {
                Number = source.Number, Stream = patch.Stream ?? source.Stream,
                ExplicitCryptFilter = source.ExplicitCryptFilter, ClearMetadata = source.ClearMetadata,
                CryptProcessed = source.CryptProcessed, OpenEmbedded = source.OpenEmbedded,
                OpenPrivateEmbedded = source.OpenPrivateEmbedded, RawRecipientGrant = source.RawRecipientGrant
            };
            foreach (var (key,value) in source)
                if (!patch.ContainsKey(key)) result.Add(key,value);
            foreach (var (key,value) in patch)
                if (value != null) result[key] = value;
            return result;
        }

        internal Dict? Dictionary(object? value) => Resolve(value) as Dict;
        internal object?[] Array(object? value) => Resolve(value) as object?[] ?? [];
        internal string Name(object? value) => Resolve(value) as string ?? "";
    }
}
