using System.Diagnostics.CodeAnalysis;
using FreeSlate.Vba.Compiling;

namespace FreeSlate.Vba.Library;

/// <summary>
/// Scripting.Dictionary: items by keys of any kind but arrays, in the order in which they came. Numbers are one key whatever their type, and a Single is what it
/// shows (0.1! is 0.1); a text is never a number ("1" and 1 are two); Empty is 0 and "" as well, whichever is there.
/// </summary>
sealed class DictionaryObject : VbaObject, ICountsObjects, IEqualityComparer<VbaValue>
{
    /// <summary>Error 32811: a key that is not there was to be removed or renamed.</summary>
    const int NoSuchElement = 32811;

    public static readonly VbaType Described = VbaType.Of<DictionaryObject>("Dictionary", t =>
    {
        t.Property("Item(Key)", (o, a) => o.Get(a[0], a.Caller), (o, a, value) => o.Put(a[0], value, a.Caller), "The item with a key. Asking for one that is not there makes it, with an empty item.");
        t.Set("Item(Key)", (o, a, value) => o.Put(a[0], value, a.Caller));
        t.Method("Add(Key, Item)", (o, a) => o.Add(a[0], a[1], a.Caller), "Puts in an item with a key that is not there yet.");
        t.Get("Count As Long", o => o.entries.Count, "How many items there are.");
        t.Method("Exists(Key) As Boolean", (o, a) => o.Find(a[0]) != null, "Whether there is an item with a key.");
        t.Method("Items As Variant", o => VbaArray.Of(o.InOrder().Select(e => e.Item).ToArray()), "All items as an array, from 0.");
        t.Let("Key(Key)", (o, a, value) => o.Rename(a[0], value, a.Caller), "Gives an item another key.");
        t.Method("Keys As Variant", o => VbaArray.Of(o.InOrder().Select(e => e.Key).ToArray()), "All keys as an array, from 0.");
        t.Method("Remove(Key)", (o, a) => o.Remove(o.Find(a[0]) ?? throw Missing(), a.Caller), "Takes an item out.");
        t.Method("RemoveAll", (o, a) => o.Clear(a.Caller), "Takes all items out.");
        t.Property("CompareMode As CompareMethod", o => o.mode, (o, value) => o.Compare(value), "How texts are compared: 0 letter by letter, 1 capital and small letters alike. It can be set as long as there are no items.");
        t.Each(o => o.Walk());
        t.Create(machine => new DictionaryObject(machine?.Region ?? VbaRegion.Current));
        t.Default("Item");
    });

    /// <summary>An item; one that was taken out still knows what came behind it, for loops that stand there.</summary>
    sealed class Entry
    {
        public VbaValue Key, Item;
        public Entry? Next, Before;
        public bool IsGone;
    }

    readonly VbaRegion region;
    readonly Dictionary<VbaValue, Entry> entries;
    Entry? first, last;
    int mode;

    DictionaryObject(VbaRegion region)
    {
        this.region = region;
        entries = new(this);
    }

    public override VbaType Type => Described;

    static VbaException Missing() => new(NoSuchElement, "Element not found");

    // ---- Which keys are one

    bool IEqualityComparer<VbaValue>.Equals(VbaValue x, VbaValue y)
    {
        if (x.kind == VbaKind.Object || y.kind == VbaKind.Object)
            return x.kind == y.kind && Equals((x.o as VbaObject)?.Identity, (y.o as VbaObject)?.Identity);
        if (x.kind == VbaKind.Null || y.kind == VbaKind.Null || x.kind == VbaKind.Error || y.kind == VbaKind.Error)
            return x.kind == y.kind && x.bits == y.bits;
        if (x.kind == VbaKind.String && y.kind == VbaKind.String)
            return mode == 0 ? VbaOperators.Order(x.o, y.o, region, false) == 0 : region.Fold(x.Characters) == region.Fold(y.Characters);
        return VbaOperators.Order(x, y, Declared.None, region, mode != 0) == 0;
    }

    int IEqualityComparer<VbaValue>.GetHashCode([DisallowNull] VbaValue key) => key.kind switch
    {
        VbaKind.Object => (key.o as VbaObject)?.Identity.GetHashCode() ?? 1,
        VbaKind.Null => 2,
        VbaKind.Error => (int)key.bits,
        VbaKind.String when mode == 0 => key.Characters.Length == 0 ? 0 : string.GetHashCode(key.Characters),
        VbaKind.String => region.Fold(key.Characters) is { Length: > 0 } text ? string.GetHashCode(text) : 0,
        VbaKind.Empty => 0,
        _ => (float)region.ToDouble(key) is var number && number == 0 ? 0 : number.GetHashCode(),
    };

    static VbaValue Checked(VbaValue key) => key.kind is VbaKind.Array or VbaKind.Record or VbaKind.LongLong ? throw VbaErrors.Invalid() : key;

    Entry? Find(VbaValue key) => entries.GetValueOrDefault(Checked(key));

    void Compare(VbaValue value)
    {
        var wanted = (int)value.bits;
        if (wanted < 0 || wanted != mode && entries.Count > 0)
            throw VbaErrors.Invalid();
        mode = wanted;
    }

    // ---- Items

    IEnumerable<Entry> InOrder()
    {
        for (var entry = first; entry != null; entry = entry.Next)
            yield return entry;
    }

    /// <summary>The keys, one after the other: what is added meanwhile comes too, what is taken out does not.</summary>
    IEnumerable<VbaValue> Walk()
    {
        var entry = first;
        while (entry != null)
        {
            if (!entry.IsGone)
                yield return entry.Key;
            entry = entry.Next;
        }
    }

    VbaValue Get(VbaValue key, VbaMachine? machine) => (Find(key) ?? Append(key, VbaValue.Empty, machine)).Item;

    void Put(VbaValue key, VbaValue item, VbaMachine? machine)
    {
        if (Find(key) is not { } entry)
        {
            Append(key, item, machine);
            return;
        }
        item = Kept(item);
        if (machine is { Counts: true })
            machine.Exchange(entry.Item, item);
        entry.Item = item;
    }

    void Add(VbaValue key, VbaValue item, VbaMachine? machine)
    {
        if (Find(key) != null)
            throw VbaErrors.Raise(VbaErrors.KeyExists);
        Append(key, item, machine);
    }

    static VbaValue Kept(VbaValue item) => item.kind is VbaKind.Array or VbaKind.Record ? VbaRecord.CopyOf(item) : item;

    Entry Append(VbaValue key, VbaValue item, VbaMachine? machine)
    {
        var entry = new Entry { Key = key, Item = Kept(item), Before = last };
        entries.Add(key, entry);
        if (last == null)
            first = entry;
        else
            last.Next = entry;
        last = entry;
        if (machine is { Counts: true })
        {
            machine.Hold(entry.Key);
            machine.Hold(entry.Item);
        }
        return entry;
    }

    void Rename(VbaValue key, VbaValue name, VbaMachine? machine)
    {
        var entry = Find(key) ?? throw Missing();
        if (Find(name) is { } other)
        {
            if (other != entry)
                throw VbaErrors.Raise(VbaErrors.KeyExists);
            return;
        }
        entries.Remove(entry.Key);
        if (machine is { Counts: true })
            machine.Exchange(entry.Key, name);
        entry.Key = name;
        entries.Add(name, entry);
    }

    void Remove(Entry entry, VbaMachine? machine)
    {
        entries.Remove(entry.Key);
        entry.IsGone = true;
        if (entry.Before == null)
            first = entry.Next;
        else
            entry.Before.Next = entry.Next;
        if (entry.Next == null)
            last = entry.Before;
        else
            entry.Next.Before = entry.Before;
        if (machine is { Counts: true })
        {
            machine.Drop(entry.Key);
            machine.Drop(entry.Item);
        }
    }

    void Clear(VbaMachine? machine)
    {
        var gone = first;
        entries.Clear();
        first = last = null;
        for (var entry = gone; entry != null; entry = entry.Next)
        {
            entry.IsGone = true;
            if (machine is { Counts: true })
            {
                machine.Drop(entry.Key);
                machine.Drop(entry.Item);
            }
        }
    }

    internal override void Released(VbaMachine machine) => Clear(machine);
}
