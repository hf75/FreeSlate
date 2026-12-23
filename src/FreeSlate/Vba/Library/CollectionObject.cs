namespace FreeSlate.Vba.Library;

/// <summary>
/// Collection: values in order, counted from 1, that may have a key each. A For Each over it goes on properly where items are added and
/// taken away meanwhile.
/// </summary>
sealed class CollectionObject : VbaObject, ICountsObjects
{
    public static readonly VbaType Described = VbaType.Of<CollectionObject>("Collection", t =>
    {
        t.Method("Item(Index)", (o, a) => o.entries[o.Find(a[0], a.Region)].Value, "The item at a place, or with a key.");
        t.Method("Add(Item, [Key], [Before], [After])", (o, a) => o.Add(a), "Puts an item at the end, or before or after another.");
        t.Method("Count As Long", o => o.count, "How many items there are.");
        t.Method("Remove(Index)", (o, a) => o.Remove(o.Find(a[0], a.Region), a.Caller), "Takes an item out.");
        t.Each(o => o.Items());
        t.Create(() => new CollectionObject());
        t.Default("Item");
        // Excel's compiler takes any name behind a Collection; what it does not have is an error only when it runs.
        t.Extensible();
    });

    sealed class Entry
    {
        public VbaValue Value;
        public string? Key;

        /// <summary>Where it stood when it was looked for last.</summary>
        public int Place;
    }

    /// <summary>The items stand from <see cref="first"/> on: taking the first out moves none.</summary>
    Entry[] slots = [];
    int first, count;
    /// <summary>The items with a key; two keys are one that are the same with Option Compare Text ("SS" finds "ß").</summary>
    Dictionary<string, Entry>? keys;
    readonly List<Position> walks = [];

    sealed class Position
    {
        /// <summary>The place of the item that comes next.</summary>
        public int Next;
    }

    public override VbaType Type => Described;

    public int Count => count;

    ReadOnlySpan<Entry> entries => slots.AsSpan(first, count);

    /// <summary>The items in order.</summary>
    IEnumerable<VbaValue> Items()
    {
        var position = new Position();
        walks.Add(position);
        try
        {
            while (position.Next < count)
                yield return slots[first + position.Next++].Value;
        }
        finally
        {
            walks.Remove(position);
        }
    }

    /// <summary>The place of an item, from 0: a text is a key, anything else a number. In an empty collection every question is error 5, else a number beyond the items is error 9.</summary>
    int Find(VbaValue index, VbaRegion region)
    {
        if (count == 0)
            throw VbaErrors.Invalid();
        if (index.AsObject is { } o)
            index = o.GetDefault();
        if (index.IsNull)
            throw VbaErrors.Mismatch();
        if (index.kind == VbaKind.String)
            return keys != null && keys.TryGetValue(index.Characters, out var entry) ? PlaceOf(entry) : throw VbaErrors.Invalid();
        var number = region.ToLong(index);
        return number >= 1 && number <= count ? number - 1 : throw VbaErrors.Raise(VbaErrors.Subscript);
    }

    int PlaceOf(Entry entry)
    {
        // It is near the place where it stood the last time.
        var all = slots.AsSpan(first, count);
        for (int down = Math.Min(entry.Place - first, count - 1), up = Math.Max(down + 1, 0); ; down--, up++)
        {
            if (down >= 0 && all[down] == entry)
                return Found(down);
            if (up < count && all[up] == entry)
                return Found(up);
        }

        int Found(int place)
        {
            entry.Place = first + place;
            return place;
        }
    }

    void Add(in VbaArguments a)
    {
        var value = a[0];
        if (value.kind is VbaKind.Array or VbaKind.Record)
            value = VbaRecord.CopyOf(value);
        string? key = null;
        if (a.Has(1))
        {
            var given = a[1].AsObject is { } o ? o.HasDefault ? o.GetDefault() : VbaValue.Nothing : a[1];
            if (given.kind != VbaKind.String)
            {
                // A number is never a key; that of an item is refused as if it were its key.
                var isPlace = (given.IsNumber || given.kind == VbaKind.Date) && a.Region.ToDouble(given) is var number && Math.Abs(number) < int.MaxValue && a.Region.ToLong(given) is var place1 && place1 >= 1 && place1 <= count;
                throw isPlace ? VbaErrors.Raise(VbaErrors.KeyExists) : VbaErrors.Mismatch();
            }
            key = given.Characters;
        }
        if (a.Has(2) && a.Has(3))
            throw VbaErrors.Invalid();
        var place = a.Has(2) ? Find(a[2], a.Region) : a.Has(3) ? Find(a[3], a.Region) + 1 : count;
        var entry = new Entry { Value = value, Key = key };
        if (key != null && !(keys ??= new(a.Region.Alike)).TryAdd(key, entry))
            throw VbaErrors.Raise(VbaErrors.KeyExists);
        if (first + count == slots.Length)
        {
            var room = new Entry[Math.Max(8, count * 2)];
            entries.CopyTo(room);
            (slots, first) = (room, 0);
        }
        System.Array.Copy(slots, first + place, slots, first + place + 1, count - place);
        slots[first + place] = entry;
        entry.Place = first + place;
        count++;
        // A loop knows the item it comes to next: what is put in before that one is not visited, nor what comes behind the last one.
        foreach (var walk in walks)
        {
            if (place <= walk.Next)
                walk.Next++;
        }
        if (a.Caller is { Counts: true } machine)
            machine.Hold(value);
    }

    void Remove(int place, VbaMachine? machine)
    {
        var entry = slots[first + place];
        if (entry.Key != null)
            keys?.Remove(entry.Key);
        if (place < count / 2)
        {
            System.Array.Copy(slots, first, slots, first + 1, place);
            slots[first++] = null!;
        }
        else
        {
            System.Array.Copy(slots, first + place + 1, slots, first + place, count - place - 1);
            slots[first + count - 1] = null!;
        }
        count--;
        foreach (var walk in walks)
        {
            if (place < walk.Next)
                walk.Next--;
        }
        if (machine is { Counts: true })
            machine.Drop(entry.Value);
    }

    internal override void Released(VbaMachine machine)
    {
        var gone = entries.ToArray();
        (slots, first, count) = ([], 0, 0);
        keys?.Clear();
        foreach (var entry in gone)
            machine.Drop(entry.Value);
    }
}
