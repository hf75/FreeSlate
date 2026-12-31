namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // The objects of a file as they stand once a plan has been carried out,
    // without writing and reading the update first. A plan can delete keys,
    // replace arrays, release objects and add new ones. What a program
    // changes through this view is what it reads from it afterwards.
    internal sealed class PlannedObjects(PdfFile file,ObjectPlan? plan)
    {
        readonly Dictionary<int,Dict> merged = [];

        internal PdfFile File => file;
        internal ObjectPlan Plan => plan ?? throw new InvalidOperationException("This view of a PDF file cannot change it.");

        internal bool IsNew(Reference r) => plan != null && r.Generation == 0 && r.Id >= plan.First && r.Id < plan.Size;

        // The address at the end of a chain of loose objects that only
        // hold another reference. A planned object always stands for itself.
        internal Reference Final(Reference r)
        {
            for (int i = 0; ; i++)
            {
                if (i > 65536) throw new InvalidDataException("Indirect reference chain limit.");
                if (IsNew(r) || plan?.Arrays.ContainsKey(r) == true || plan?.Reused.ContainsKey(r) == true ||
                    plan?.Redefined.ContainsKey(r) == true) return r;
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
            if (plan.Redefined.TryGetValue(r,out var other)) return other;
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

        internal Reference Add(object? item) => Plan.Add(item);

        // Set an entry of an object as planned, whether it exists already or is new.
        // Null removes the entry. The values themselves are never changed in place.
        internal void Set(Reference r,string key,object? value)
        {
            r = Final(r);
            var owner = Dictionary(r) ?? throw new InvalidDataException("Expected a PDF dictionary.");
            if (IsNew(r) || Plan.Reused.ContainsKey(r) || Plan.Redefined.ContainsKey(r))
            {
                if (value == null) owner.Remove(key);
                else owner[key] = value;
                return;
            }
            var patch = Plan.Patch(owner);
            patch[key] = value;
            if (owner.Stream != null) patch.Stream ??= owner.Stream;
            Refresh(owner);
        }

        /// <summary>Give a stream other content. Everything else it says stays.</summary>
        internal void Rewrite(Reference r,byte[] content)
        {
            r = Final(r);
            var owner = Dictionary(r);
            if (owner?.Stream == null) throw new InvalidDataException("Expected a PDF stream.");
            var stream = PageOverlay.Stream(content);
            foreach (var key in new[] { "Filter","DecodeParms","F","FFilter","FDecodeParms","DL" })
                if (owner.ContainsKey(key) || stream.ContainsKey(key)) Set(r,key,stream.Get(key));
            if (IsNew(r) || Plan.Reused.ContainsKey(r) || Plan.Redefined.ContainsKey(r)) owner.Stream = stream.Stream;
            else
            {
                Plan.Patch(owner).Stream = stream.Stream;
                Refresh(owner);
            }
        }

        /// <summary>Give a picture other data in the form in which it is stored already.</summary>
        internal void Refill(Reference r,byte[] data,string filter,object? parameters)
        {
            r = Final(r);
            var owner = Dictionary(r);
            if (owner?.Stream == null) throw new InvalidDataException("Expected a PDF stream.");
            foreach (var (key,value) in new (string,object?)[] { ("Filter",filter),("DecodeParms",parameters),("DL",null) })
                if (value != null || owner.ContainsKey(key)) Set(r,key,value);
            if (IsNew(r) || Plan.Reused.ContainsKey(r) || Plan.Redefined.ContainsKey(r)) owner.Stream = data;
            else
            {
                Plan.Patch(owner).Stream = data;
                Refresh(owner);
            }
        }

        /// <summary>Take an object out of the document, with everything it still says. Whatever refers to it reads null.</summary>
        internal void Erase(Reference r)
        {
            r = Final(r);
            if (IsNew(r) || Stored(r) != null) Become(r,null);
        }

        /// <summary>Let another object take the place of one, for everything that refers to it.</summary>
        internal void Become(Reference r,object? value)
        {
            r = Final(r);
            if (IsNew(r))
            {
                Plan.Added[r.Id-Plan.First] = value;
                return;
            }
            Plan.Changed.Remove(r.Id);
            Plan.Arrays.Remove(r);
            Plan.Redefined[r] = value;
            merged.Remove(r.Id);
        }

        // Give a new object, which was only a number so far, its value.
        internal void Fill(Reference r,object? value)
        {
            if (!IsNew(r)) throw new InvalidOperationException("Expected a new PDF object.");
            Plan.Added[r.Id-Plan.First] = value;
        }

        /// <summary>12.6.2. What comes to the place of an action that is gone: the actions that followed it.</summary>
        internal object? Following(object? next)
        {
            if (Resolve(next) is not object?[] several) return next;
            if (several.Length < 2) return several.FirstOrDefault();
            var first = ObjectPlan.Copy(Dictionary(several[0]),"Next");
            var own = Dictionary(several[0])!.Get("Next");
            object?[] before = Resolve(own) switch { null => [], object?[] list => list, _ => [own] };
            first["Next"] = before.Concat(several[1..]).ToArray();
            return first;
        }

        /// <summary>Whether a value is still the one that was there.</summary>
        internal static bool Same(object? now,object? before) => ReferenceEquals(now,before) || now is Reference && Equals(now,before);

        /// <summary>12.6. What is left of an action and of those that follow it. Null if this is nothing.</summary>
        /// <param name="goes">Whether an action drops out of its sequence. Otherwise it can name the entries that change.</param>
        internal object? Actions(object? raw,Func<Dict,Dict,bool> goes,int depth = 0)
        {
            if (depth > 48 || Dictionary(raw) is not { Stream:null } action) return raw;
            var next = action.Get("Next");
            object? rest = next;
            if (Resolve(next) is object?[] several)
            {
                var kept = new List<object?>();
                foreach (var item in several)
                    if (Actions(item,goes,depth+1) is { } left) kept.Add(left);
                if (kept.Count != several.Length || kept.Where((k,i) => !Same(k,several[i])).Any()) rest = kept.Count == 0 ? null : kept.ToArray();
            }
            else if (next != null) rest = Actions(next,goes,depth+1);
            var change = new Dict();
            if (goes(action,change)) return Following(rest);
            if (!Same(rest,next)) change["Next"] = rest;
            if (change.Count == 0) return raw;
            if (raw is Reference r)
            {
                foreach (var (key,value) in change) Set(r,key,value);
                return raw;
            }
            return Changed(action,change);
        }

        /// <summary>12.6.3. What is left of the actions that belong to the events of an object.</summary>
        /// <param name="rest">What is left of one of them, by the name of its event.</param>
        internal object? Events(object? raw,Func<string,object?,object?> rest)
        {
            if (Dictionary(raw) is not { Stream:null } events) return raw;
            var change = new Dict();
            foreach (var (name,action) in events.ToArray())
                if (rest(name,action) is var next && !Same(next,action)) change[name] = next;
            if (change.Count == 0) return raw;
            var copy = Changed(events,change);
            return copy.Count == 0 ? null : copy;
        }

        static Dict Changed(Dict source,Dict change)
        {
            var copy = ObjectPlan.Copy(source);
            foreach (var (key,value) in change)
                if (value == null) copy.Remove(key);
                else copy[key] = value;
            return copy;
        }

        /// <summary>Whether a value says the same as one of another document. What is too large to tell counts as different.</summary>
        internal bool Alike(object? own,PlannedObjects other,object? theirs,Action? step = null)
        {
            int remaining = 20_000;
            return Agree(own,theirs,0);

            bool Agree(object? a,object? b,int depth)
            {
                step?.Invoke();
                if (--remaining < 0 || depth > 16) return false;
                (a,b) = (Resolve(a),other.Resolve(b));
                switch (a)
                {
                    case null: return b == null;
                    case byte[] text: return b is byte[] same && text.AsSpan().SequenceEqual(same);
                    case double or int: return Number(a) == other.Number(b);
                    case object?[] items:
                        if (b is not object?[] others || others.Length != items.Length) return false;
                        for (int i = 0; i < items.Length; i++)
                            if (!Agree(items[i],others[i],depth+1)) return false;
                        return true;
                    case Dict d:
                        if (b is not Dict e || (d.Stream == null) != (e.Stream == null) || d.Stream != null && !d.Stream.AsSpan().SequenceEqual(e.Stream)) return false;
                        foreach (var key in d.Keys.Union(e.Keys))
                            if (key is not ("Length" or "Type") && !Agree(d.Get(key),e.Get(key),depth+1)) return false;
                        return true;
                    default: return a.Equals(b);
                }
            }
        }

        // A dictionary stored inside its owner gets an object of its own, so
        // that it can be changed and other objects can refer to it.
        internal Reference? Own(Reference owner,string key,bool create = false)
        {
            var raw = Dictionary(owner)?.Get(key);
            if (raw is Reference r && Dictionary(r) is { Stream:null }) return Final(r);
            if (raw is not Dict { Stream:null } && !create) return null;
            var own = Add(ObjectPlan.Copy(raw as Dict));
            Set(owner,key,own);
            return own;
        }

        internal Dict? Dictionary(object? value) => Resolve(value) as Dict;
        internal object?[] Array(object? value) => Resolve(value) as object?[] ?? [];
        internal string Name(object? value) => Resolve(value) as string ?? "";
        // What a program writes can be an integer, what is read from a file never is.
        internal double? Number(object? value) => Resolve(value) switch { double d => d, int i => i, _ => null };
        internal int? Natural(object? value) => Number(value) is { } n && n >= 0 && n <= int.MaxValue && n == Math.Truncate(n) ? (int)n : null;
    }
}
