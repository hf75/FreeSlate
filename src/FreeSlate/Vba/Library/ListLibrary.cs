using System.Text;

namespace FreeSlate.Vba.Library;

/// <summary>
/// The lists of .NET that programs make with CreateObject("System.Collections.ArrayList") and their like. Excel lets them do so only where the old .NET Framework 3.5 is installed; what they
/// do is written here after its documentation, not measured. A method that .NET has in several forms has numbers there ("Append_3"), which are kept as programs write them.
/// </summary>
static class ListLibrary
{
    public static readonly VbaLibrary Library = new("mscorlib",
        l => l.Add(ArrayListObject.Described, SortedListObject.Described, HashtableObject.Described, QueueObject.Described, StackObject.Described, StringBuilderObject.Described, EntryObject.Described), "mscorlib.dll");
}

/// <summary>What the lists have in common: how values are compared, and the errors.</summary>
abstract class ListObject : VbaObject
{
    /// <summary>The numbers .NET gives its exceptions.</summary>
    const int BadPlace = -2146233086, BadState = -2146233079, NoValue = -2147467261;

    protected static VbaException OutOfRange() => new(BadPlace, "The index is outside of the list.", "mscorlib");

    protected static VbaException Impossible(string why) => new(BadState, why, "mscorlib");

    protected static VbaException NeedsKey() => new(NoValue, "A key cannot be empty.", "mscorlib");

    /// <summary>Counts every change, for loops that notice one.</summary>
    protected int changes;

    /// <summary>The values one after the other; error where the list is changed meanwhile.</summary>
    protected IEnumerable<VbaValue> Walk(IEnumerable<VbaValue> values)
    {
        var before = changes;
        foreach (var value in values)
        {
            yield return value;
            if (before != changes)
                throw Impossible("The list was changed while it was walked through.");
        }
    }

    /// <summary>Currency and Decimal are the same in .NET.</summary>
    static VbaKind KindOf(in VbaValue value) => value.kind == VbaKind.Currency ? VbaKind.Decimal : value.kind;

    /// <summary>Whether two values are the same: of one type only, so 1 and CLng(1) are not.</summary>
    internal static bool Equal(in VbaValue a, in VbaValue b)
    {
        if (KindOf(a) != KindOf(b))
            return false;
        return a.kind switch
        {
            VbaKind.Object => ReferenceEquals(a.AsObject?.Identity, b.AsObject?.Identity),
            VbaKind.String => a.Characters == b.Characters,
            VbaKind.Currency or VbaKind.Decimal => a.DecimalValue == b.DecimalValue,
            VbaKind.Double or VbaKind.Single or VbaKind.Date => a.Number.Equals(b.Number),
            VbaKind.Array or VbaKind.Record => ReferenceEquals(a.o, b.o),
            _ => a.bits == b.bits,
        };
    }

    /// <summary>A number for a value, the same for values that are the same.</summary>
    internal static int Hash(in VbaValue value) => value.kind switch
    {
        VbaKind.String => value.Characters.GetHashCode(StringComparison.Ordinal),
        VbaKind.Object => value.AsObject?.Identity.GetHashCode() ?? 0,
        VbaKind.Currency or VbaKind.Decimal => value.DecimalValue.GetHashCode(),
        VbaKind.Double or VbaKind.Single or VbaKind.Date => value.Number.GetHashCode(),
        _ => value.bits.GetHashCode(),
    };

    /// <summary>The order of two values: texts by the language, small letters before the same large ones; Empty first. Values of different types have none.</summary>
    internal static int Order(in VbaValue a, in VbaValue b, VbaRegion region)
    {
        if (a.IsEmpty || b.IsEmpty)
            return (a.IsEmpty ? 0 : 1) - (b.IsEmpty ? 0 : 1);
        if (KindOf(a) != KindOf(b) || a.kind is VbaKind.Object or VbaKind.Array or VbaKind.Record or VbaKind.Null)
            throw Impossible("Two of the values cannot be compared.");
        switch (a.kind)
        {
            case VbaKind.String:
                var (x, y) = (a.Characters.ToString(), b.Characters.ToString());
                var order = region.Compare(x, y, text: true);
                for (var i = 0; order == 0 && i < Math.Min(x.Length, y.Length); i++)
                    order = x[i] == y[i] ? 0 : char.IsLower(x[i]) != char.IsLower(y[i]) ? char.IsLower(x[i]) ? -1 : 1 : x[i] - y[i];
                return order != 0 ? order : x.Length - y.Length;
            case VbaKind.Currency or VbaKind.Decimal:
                return a.DecimalValue.CompareTo(b.DecimalValue);
            case VbaKind.Boolean:
                return (a.bits != 0).CompareTo(b.bits != 0);
            case VbaKind.Double or VbaKind.Single or VbaKind.Date:
                return a.Number.CompareTo(b.Number);
            default:
                return a.bits.CompareTo(b.bits);
        }
    }

    /// <summary>Sorts a piece of a list.</summary>
    protected static void Sort(List<VbaValue> items, int index, int count, VbaRegion region)
    {
        try
        {
            items.Sort(index, count, Comparer<VbaValue>.Create((a, b) => Order(a, b, region)));
        }
        catch (InvalidOperationException e) when (e.InnerException is VbaException inner)
        {
            throw inner;
        }
    }

    protected static void Check(int index, int count, int length)
    {
        if (index < 0 || count < 0 || index > length - count)
            throw OutOfRange();
    }

    /// <summary>The values of another list or of an array.</summary>
    protected static IEnumerable<VbaValue> Values(in VbaValue value)
    {
        if (value.AsArray is { } array)
            return Enumerable.Range(0, array.Length).Select(i => array.ElementAt(i)).ToList();
        return value.AsObject is ListObject list ? list.All.ToList() : throw VbaErrors.Mismatch();
    }

    internal abstract IEnumerable<VbaValue> All { get; }

    protected static VbaValue Array(IEnumerable<VbaValue> values) => VbaArray.Of(values.ToArray());

    /// <summary>What every object of .NET has.</summary>
    protected static void Describe<T>(VbaTypeBuilder<T> t) where T : ListObject
    {
        t.Method("ToString As String", o => "System.Collections." + o.TypeName, "The name of its type.");
        t.Method("Equals(Obj) As Boolean", (o, a) => ReferenceEquals(a[0].AsObject, o), "Whether it is the same object.");
        t.Method("GetHashCode As Long", o => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(o), "A number for the object.");
        t.Get("IsSynchronized As Boolean", _ => false, "Whether several threads may use it.");
    }
}

/// <summary>System.Collections.ArrayList: values in order, from 0.</summary>
sealed class ArrayListObject : ListObject
{
    public static readonly VbaType Described = VbaType.Of<ArrayListObject>("ArrayList", t =>
    {
        Describe(t);
        t.Property("Item(Index As Long)", (o, a) => o.items[o.At(a[0])], (o, a, value) => o.Change(o.At(a[0]), value), "The value at a place.");
        t.Get("Count As Long", o => o.items.Count, "How many values there are.");
        t.Property("Capacity As Long", o => o.items.Capacity, (o, value) => o.items.Capacity = value.bits >= o.items.Count && value.bits <= 1 << 24 ? (int)value.bits : throw OutOfRange(), "How many values there is room for.");
        t.Get("IsFixedSize As Boolean", _ => false, "Whether its length cannot change.");
        t.Get("IsReadOnly As Boolean", _ => false, "Whether its values cannot change.");
        t.Method("Add(Value) As Long", (o, a) => o.Add(a[0]), "Puts a value at the end; its place.");
        t.Method("AddRange(C)", (o, a) => o.Insert(o.items.Count, Values(a[0])), "Puts the values of another list or of an array at the end.");
        t.Method("Insert(Index As Long, Value)", (o, a) => o.Insert((int)a[0].bits, [VbaRecord.CopyOf(a[1])]), "Puts a value before another.");
        t.Method("InsertRange(Index As Long, C)", (o, a) => o.Insert((int)a[0].bits, Values(a[1])), "Puts the values of another list before one.");
        t.Method("SetRange(Index As Long, C)", (o, a) => o.SetRange((int)a[0].bits, Values(a[1]).ToList()), "Puts the values of another list in the place of some.");
        t.Method("Remove(Obj)", (o, a) => o.Remove(a[0]), "Takes the first out that is the same; nothing where there is none.");
        t.Method("RemoveAt(Index As Long)", (o, a) => o.RemoveRange(o.At(a[0]), 1), "Takes out the one at a place.");
        t.Method("RemoveRange(Index As Long, Count As Long)", (o, a) => o.RemoveRange((int)a[0].bits, (int)a[1].bits), "Takes out several.");
        t.Method("Clear", o => o.RemoveRange(0, o.items.Count), "Takes all out.");
        t.Method("Contains(Item) As Boolean", (o, a) => o.Find(a[0], 0, o.items.Count) >= 0, "Whether a value of the same type is in it: 1 is not CLng(1).");
        t.Method("IndexOf(Value, [StartIndex As Long], [Count As Long])", (o, a) => o.IndexOf(a), "The place of the first that is the same, -1 for none.");
        t.Method("IndexOf_2(Value, StartIndex As Long) As Long", (o, a) => o.IndexOf(a), "As IndexOf.");
        t.Method("IndexOf_3(Value) As Long", (o, a) => o.IndexOf(a), "As IndexOf.");
        t.Method("LastIndexOf(Value) As Long", (o, a) => o.LastIndexOf(a[0]), "The place of the last that is the same, -1 for none.");
        t.Method("BinarySearch(Value) As Long", (o, a) => o.Search(a[0], a.Region), "The place of a value in a sorted list; where there is none, the place it would have, less than 0.");
        t.Method("Sort", (o, a) => o.Sort(0, o.items.Count, a.Region), "Puts the values in order; all are of one type.");
        t.Method("Reverse", (o, _) => o.Reverse(0, o.items.Count), "Turns the order round.");
        t.Method("Reverse_2(Index As Long, Count As Long)", (o, a) => o.Reverse((int)a[0].bits, (int)a[1].bits), "Turns the order of some round.");
        t.Method("ToArray", o => Array(o.items), "The values as an array.");
        t.Method("Clone As Object", o => new ArrayListObject(o.items), "Another list with the same values.");
        t.Method("GetRange(Index As Long, Count As Long) As Object", (o, a) => o.Range((int)a[0].bits, (int)a[1].bits), "A list of some of the values.");
        t.Method("TrimToSize", (o, _) => o.items.TrimExcess(), "Gives back room that is not used.");
        t.Hide("IndexOf_2, IndexOf_3, Reverse_2, IsSynchronized, GetHashCode, Equals");
        t.Each(o => o.Walk(o.items));
        t.Create(() => new ArrayListObject([]));
        t.Default("Item");
    });

    readonly List<VbaValue> items;

    public ArrayListObject(IEnumerable<VbaValue> values) => items = [.. values];

    public override VbaType Type => Described;

    internal override IEnumerable<VbaValue> All => items;

    int At(in VbaValue index) => index.bits >= 0 && index.bits < items.Count ? (int)index.bits : throw OutOfRange();

    int Add(in VbaValue value)
    {
        changes++;
        items.Add(VbaRecord.CopyOf(value));
        return items.Count - 1;
    }

    void Change(int index, in VbaValue value)
    {
        changes++;
        items[index] = VbaRecord.CopyOf(value);
    }

    void Insert(int index, IEnumerable<VbaValue> values)
    {
        Check(index, 0, items.Count);
        changes++;
        items.InsertRange(index, values);
    }

    void SetRange(int index, List<VbaValue> values)
    {
        Check(index, values.Count, items.Count);
        changes++;
        for (var i = 0; i < values.Count; i++)
            items[index + i] = values[i];
    }

    void Remove(in VbaValue value)
    {
        if (Find(value, 0, items.Count) is >= 0 and var index)
            RemoveRange(index, 1);
    }

    void RemoveRange(int index, int count)
    {
        Check(index, count, items.Count);
        changes++;
        items.RemoveRange(index, count);
    }

    int IndexOf(in VbaArguments a)
    {
        var from = a.Count > 1 && a.Has(1) ? (int)a[1].bits : 0;
        if (from < 0 || from > items.Count)
            throw OutOfRange();
        var count = a.Count > 2 && a.Has(2) ? (int)a[2].bits : items.Count - from;
        Check(from, count, items.Count);
        return Find(a[0], from, count);
    }

    int Find(in VbaValue value, int from, int count)
    {
        for (var i = from; i < from + count; i++)
        {
            if (Equal(items[i], value))
                return i;
        }
        return -1;
    }

    int LastIndexOf(in VbaValue value)
    {
        for (var i = items.Count - 1; i >= 0; i--)
        {
            if (Equal(items[i], value))
                return i;
        }
        return -1;
    }

    int Search(in VbaValue value, VbaRegion region)
    {
        var (low, high) = (0, items.Count - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            switch (Order(items[middle], value, region))
            {
                case 0:
                    return middle;
                case < 0:
                    low = middle + 1;
                    break;
                default:
                    high = middle - 1;
                    break;
            }
        }
        return ~low;
    }

    void Sort(int index, int count, VbaRegion region)
    {
        changes++;
        Sort(items, index, count, region);
    }

    void Reverse(int index, int count)
    {
        Check(index, count, items.Count);
        changes++;
        items.Reverse(index, count);
    }

    ArrayListObject Range(int index, int count)
    {
        Check(index, count, items.Count);
        return new(items.GetRange(index, count));
    }
}

/// <summary>A key and its value, as a For Each over a SortedList or a Hashtable gives them.</summary>
sealed class EntryObject(VbaValue key, VbaValue value) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<EntryObject>("DictionaryEntry", t =>
    {
        t.Get("Key", o => o.Key, "The key.");
        t.Get("Value", o => o.Value, "The value.");
    });

    VbaValue Key => key;
    VbaValue Value => value;

    public override VbaType Type => Described;
}

/// <summary>System.Collections.SortedList: values with keys, in the order of the keys.</summary>
sealed class SortedListObject : ListObject
{
    public static readonly VbaType Described = VbaType.Of<SortedListObject>("SortedList", t =>
    {
        Describe(t);
        t.Property("Item(Key)", (o, a) => o.Find(a[0], a.Region) is >= 0 and var index ? o.values[index] : default, (o, a, value) => o.Put(a[0], value, a.Region), "The value of a key, Empty for a key that is not there; a new key is put in.");
        t.Get("Count As Long", o => o.keys.Count, "How many keys there are.");
        t.Property("Capacity As Long", o => o.keys.Capacity, (o, value) => o.keys.Capacity = value.bits >= o.keys.Count && value.bits <= 1 << 24 ? (int)value.bits : throw OutOfRange(), "How many keys there is room for.");
        t.Get("IsFixedSize As Boolean", _ => false, "Whether its length cannot change.");
        t.Get("IsReadOnly As Boolean", _ => false, "Whether its values cannot change.");
        t.Get("Keys As Object", o => new ArrayListObject(o.keys), "The keys in order.");
        t.Get("Values As Object", o => new ArrayListObject(o.values), "The values in the order of their keys.");
        t.Method("Add(Key, Value)", (o, a) => o.Add(a[0], a[1], a.Region), "Puts a value in with a new key; error 5 for one that is there.");
        t.Method("Clear", o => o.Clear(), "Takes all out.");
        t.Method("Clone As Object", o => o.Copy(), "Another list with the same keys and values.");
        t.Method("Contains(Key) As Boolean", (o, a) => o.Find(a[0], a.Region) >= 0, "Whether there is a key.");
        t.Method("ContainsKey(Key) As Boolean", (o, a) => o.Find(a[0], a.Region) >= 0, "Whether there is a key.");
        t.Method("ContainsValue(Value) As Boolean", (o, a) => o.IndexOf(a[0]) >= 0, "Whether a value is in it.");
        t.Method("GetByIndex(Index As Long)", (o, a) => o.values[o.At(a[0])], "The value at a place, from 0.");
        t.Method("GetKey(Index As Long)", (o, a) => o.keys[o.At(a[0])], "The key at a place, from 0.");
        t.Method("GetKeyList As Object", o => new ArrayListObject(o.keys), "The keys in order.");
        t.Method("GetValueList As Object", o => new ArrayListObject(o.values), "The values in the order of their keys.");
        t.Method("IndexOfKey(Key) As Long", (o, a) => Math.Max(-1, o.Find(a[0], a.Region)), "The place of a key, -1 for none.");
        t.Method("IndexOfValue(Value) As Long", (o, a) => o.IndexOf(a[0]), "The place of the first value that is the same, -1 for none.");
        t.Method("Remove(Key)", (o, a) => o.Remove(o.Find(a[0], a.Region)), "Takes a key out with its value; nothing where there is none.");
        t.Method("RemoveAt(Index As Long)", (o, a) => o.Remove(o.At(a[0])), "Takes out the one at a place.");
        t.Method("SetByIndex(Index As Long, Value)", (o, a) => o.Change(o.At(a[0]), a[1]), "Gives the key at a place another value.");
        t.Method("TrimToSize", (o, _) => o.keys.TrimExcess(), "Gives back room that is not used.");
        t.Hide("IsSynchronized, GetHashCode, Equals");
        t.Each(o => o.Walk(o.keys.Zip(o.values, (key, value) => (VbaValue)new EntryObject(key, value))));
        t.Create(() => new SortedListObject());
        t.Default("Item");
    });

    readonly List<VbaValue> keys = [], values = [];

    public override VbaType Type => Described;

    internal override IEnumerable<VbaValue> All => values;

    int At(in VbaValue index) => index.bits >= 0 && index.bits < keys.Count ? (int)index.bits : throw OutOfRange();

    /// <summary>The place of a key; ~ of the one it would have where it is not there.</summary>
    int Find(in VbaValue key, VbaRegion region)
    {
        if (key.IsEmpty || key.IsNothing)
            throw NeedsKey();
        var (low, high) = (0, keys.Count - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var order = Order(keys[middle], key, region);
            if (order == 0)
                return middle;
            if (order < 0)
                low = middle + 1;
            else
                high = middle - 1;
        }
        return ~low;
    }

    void Add(in VbaValue key, in VbaValue value, VbaRegion region)
    {
        var index = Find(key, region);
        if (index >= 0)
            throw VbaErrors.Invalid();
        changes++;
        keys.Insert(~index, VbaRecord.CopyOf(key));
        values.Insert(~index, VbaRecord.CopyOf(value));
    }

    void Put(in VbaValue key, in VbaValue value, VbaRegion region)
    {
        if (Find(key, region) is >= 0 and var index)
            Change(index, value);
        else
            Add(key, value, region);
    }

    void Change(int index, in VbaValue value)
    {
        changes++;
        values[index] = VbaRecord.CopyOf(value);
    }

    void Remove(int index)
    {
        if (index < 0)
            return;
        changes++;
        keys.RemoveAt(index);
        values.RemoveAt(index);
    }

    void Clear()
    {
        changes++;
        keys.Clear();
        values.Clear();
    }

    int IndexOf(in VbaValue value)
    {
        for (var i = 0; i < values.Count; i++)
        {
            if (Equal(values[i], value))
                return i;
        }
        return -1;
    }

    SortedListObject Copy()
    {
        var copy = new SortedListObject();
        copy.keys.AddRange(keys);
        copy.values.AddRange(values);
        return copy;
    }
}

/// <summary>System.Collections.Hashtable: values with keys. .NET gives them in an order of its own that means nothing; here it is the one in which they came.</summary>
sealed class HashtableObject : ListObject
{
    sealed class Keys : IEqualityComparer<VbaValue>
    {
        public bool Equals(VbaValue x, VbaValue y) => Equal(x, y);

        public int GetHashCode(VbaValue value) => Hash(value);
    }

    public static readonly VbaType Described = VbaType.Of<HashtableObject>("Hashtable", t =>
    {
        Describe(t);
        t.Property("Item(Key)", (o, a) => o.entries.GetValueOrDefault(Key(a[0])), (o, a, value) => o.Put(a[0], value), "The value of a key, Empty for a key that is not there; a new key is put in.");
        t.Get("Count As Long", o => o.entries.Count, "How many keys there are.");
        t.Get("IsFixedSize As Boolean", _ => false, "Whether its length cannot change.");
        t.Get("IsReadOnly As Boolean", _ => false, "Whether its values cannot change.");
        t.Get("Keys As Object", o => new ArrayListObject(o.entries.Keys), "The keys.");
        t.Get("Values As Object", o => new ArrayListObject(o.entries.Values), "The values.");
        t.Method("Add(Key, Value)", (o, a) => o.Add(a[0], a[1]), "Puts a value in with a new key; error 5 for one that is there.");
        t.Method("Clear", o => o.Clear(), "Takes all out.");
        t.Method("Clone As Object", o => new HashtableObject(o.entries), "Another table with the same keys and values.");
        t.Method("Contains(Key) As Boolean", (o, a) => o.entries.ContainsKey(Key(a[0])), "Whether there is a key.");
        t.Method("ContainsKey(Key) As Boolean", (o, a) => o.entries.ContainsKey(Key(a[0])), "Whether there is a key.");
        t.Method("ContainsValue(Value) As Boolean", (o, a) => o.Has(a[0]), "Whether a value is in it.");
        t.Method("Remove(Key)", (o, a) => o.Remove(a[0]), "Takes a key out with its value; nothing where there is none.");
        t.Hide("IsSynchronized, GetHashCode, Equals");
        t.Each(o => o.Walk(o.entries.Select(e => (VbaValue)new EntryObject(e.Key, e.Value))));
        t.Create(() => new HashtableObject([]));
        t.Default("Item");
    });

    readonly Dictionary<VbaValue, VbaValue> entries;

    HashtableObject(Dictionary<VbaValue, VbaValue> values) => entries = new(values, new Keys());

    public override VbaType Type => Described;

    internal override IEnumerable<VbaValue> All => entries.Values;

    static VbaValue Key(in VbaValue key) => key.IsEmpty || key.IsNothing ? throw NeedsKey() : VbaRecord.CopyOf(key);

    void Add(in VbaValue key, in VbaValue value)
    {
        if (!entries.TryAdd(Key(key), VbaRecord.CopyOf(value)))
            throw VbaErrors.Invalid();
        changes++;
    }

    void Put(in VbaValue key, in VbaValue value)
    {
        changes++;
        entries[Key(key)] = VbaRecord.CopyOf(value);
    }

    void Remove(in VbaValue key)
    {
        changes++;
        entries.Remove(Key(key));
    }

    void Clear()
    {
        changes++;
        entries.Clear();
    }

    bool Has(in VbaValue value)
    {
        foreach (var other in entries.Values)
        {
            if (Equal(other, value))
                return true;
        }
        return false;
    }
}

/// <summary>System.Collections.Queue: what came first goes first.</summary>
sealed class QueueObject : ListObject
{
    public static readonly VbaType Described = VbaType.Of<QueueObject>("Queue", t =>
    {
        Describe(t);
        t.Get("Count As Long", o => o.items.Count, "How many values there are.");
        t.Method("Enqueue(Obj)", (o, a) => o.Add(a[0]), "Puts a value at the end.");
        t.Method("Dequeue", o => o.Take(), "Takes the first value out.");
        t.Method("Peek", o => o.items.Count > 0 ? o.items.Peek() : throw Impossible("The queue is empty."), "The first value, which stays.");
        t.Method("Contains(Obj) As Boolean", (o, a) => o.Has(a[0]), "Whether a value is in it.");
        t.Method("Clear", o => o.Clear(), "Takes all out.");
        t.Method("ToArray", o => Array(o.items), "The values as an array, the first first.");
        t.Method("Clone As Object", o => new QueueObject(o.items), "Another queue with the same values.");
        t.Method("TrimToSize", (o, _) => o.items.TrimExcess(), "Gives back room that is not used.");
        t.Hide("IsSynchronized, GetHashCode, Equals");
        t.Each(o => o.Walk(o.items));
        t.Create(() => new QueueObject([]));
        t.Default("ToString");
    });

    readonly Queue<VbaValue> items;

    QueueObject(IEnumerable<VbaValue> values) => items = new(values);

    public override VbaType Type => Described;

    internal override IEnumerable<VbaValue> All => items;

    void Add(in VbaValue value)
    {
        changes++;
        items.Enqueue(VbaRecord.CopyOf(value));
    }

    VbaValue Take()
    {
        changes++;
        return items.Count > 0 ? items.Dequeue() : throw Impossible("The queue is empty.");
    }

    bool Has(VbaValue value) => items.Any(i => Equal(i, value));

    void Clear()
    {
        changes++;
        items.Clear();
    }
}

/// <summary>System.Collections.Stack: what came last goes first.</summary>
sealed class StackObject : ListObject
{
    public static readonly VbaType Described = VbaType.Of<StackObject>("Stack", t =>
    {
        Describe(t);
        t.Get("Count As Long", o => o.items.Count, "How many values there are.");
        t.Method("Push(Obj)", (o, a) => o.Add(a[0]), "Puts a value on top.");
        t.Method("Pop", o => o.Take(), "Takes the value on top away.");
        t.Method("Peek", o => o.items.Count > 0 ? o.items.Peek() : throw Impossible("The stack is empty."), "The value on top, which stays.");
        t.Method("Contains(Obj) As Boolean", (o, a) => o.Has(a[0]), "Whether a value is in it.");
        t.Method("Clear", o => o.Clear(), "Takes all away.");
        t.Method("ToArray", o => Array(o.items), "The values as an array, the one on top first.");
        t.Method("Clone As Object", o => new StackObject(o.items.Reverse()), "Another stack with the same values.");
        t.Hide("IsSynchronized, GetHashCode, Equals");
        t.Each(o => o.Walk(o.items));
        t.Create(() => new StackObject([]));
        t.Default("ToString");
    });

    readonly Stack<VbaValue> items;

    StackObject(IEnumerable<VbaValue> values) => items = new(values);

    public override VbaType Type => Described;

    internal override IEnumerable<VbaValue> All => items;

    void Add(in VbaValue value)
    {
        changes++;
        items.Push(VbaRecord.CopyOf(value));
    }

    VbaValue Take()
    {
        changes++;
        return items.Count > 0 ? items.Pop() : throw Impossible("The stack is empty.");
    }

    bool Has(VbaValue value) => items.Any(i => Equal(i, value));

    void Clear()
    {
        changes++;
        items.Clear();
    }
}

/// <summary>System.Text.StringBuilder: a text that is put together piece by piece without being copied each time.</summary>
sealed class StringBuilderObject : VbaObject
{
    /// <summary>No text is longer.</summary>
    const int Most = 1 << 29;

    public static readonly VbaType Described = VbaType.Of<StringBuilderObject>("StringBuilder", t =>
    {
        t.Method("ToString As String", o => o.text.ToString(), "The text.");
        t.Method("ToString_2(StartIndex As Long, Length As Long) As String", (o, a) => o.text.ToString(o.Within(a[0]), o.Rest(a[0], a[1])), "A piece of the text.");
        t.Property("Length As Long", o => o.text.Length, (o, value) => o.text.Length = value.bits is >= 0 and <= Most ? (int)value.bits : throw VbaErrors.Invalid(), "How many characters it has; what is behind another length is cut off.");
        t.Property("Capacity As Long", o => o.text.Capacity, (o, value) => o.text.Capacity = value.bits >= o.text.Length && value.bits <= Most ? (int)value.bits : throw VbaErrors.Invalid(), "How many characters there is room for.");
        t.Get("MaxCapacity As Long", _ => int.MaxValue, "How long it may become.");
        t.Property("Chars(Index As Long) As Integer", (o, a) => (short)o.text[o.Within(a[0], 1)], (o, a, value) => o.text[o.Within(a[0], 1)] = (char)value.bits, "The code of a character.");
        // Every type of a value has an Append of its own; for a text all do the same.
        foreach (var number in (string[])["Append", "Append_3", "Append_5", "Append_6", "Append_7", "Append_9", "Append_10", "Append_11", "Append_12", "Append_13", "Append_14", "Append_18"])
            t.Method(number + (number == "Append" ? "(Value, [RepeatCount As Long = 1]) As Object" : "(Value) As Object"), (o, a) => o.Append(a), "Puts a value at the end.");
        t.Method("Append_4(Value As String, StartIndex As Long, Count As Long) As Object", (o, a) => o.Add(Piece(a[0], a[1], a[2])), "Puts a piece of a text at the end.");
        t.Method("AppendLine As Object", (o, _) => o.Add("\r\n"), "Puts the end of a line at the end.");
        t.Method("AppendLine_2(Value As String) As Object", (o, a) => o.Add(a[0].ToText() + "\r\n"), "Puts a line at the end.");
        t.Method("AppendFormat(Format As String, ParamArray Args() As Variant) As Object", (o, a) => o.Add(Filled(a, 0)), "Puts a text at the end in which {0}, {1} … stand for the values.");
        t.Method("AppendFormat_2(Format As String, ParamArray Args() As Variant) As Object", (o, a) => o.Add(Filled(a, 0)), "As AppendFormat.");
        t.Method("AppendFormat_3(Format As String, ParamArray Args() As Variant) As Object", (o, a) => o.Add(Filled(a, 0)), "As AppendFormat.");
        t.Method("Insert(Index As Long, Value As String, [Count As Long = 1]) As Object", (o, a) => o.Insert(a), "Puts a text before a character.");
        t.Method("Insert_2(Index As Long, Value As String) As Object", (o, a) => o.Insert(a), "Puts a text before a character.");
        t.Method("Remove(StartIndex As Long, Length As Long) As Object", (o, a) => o.Remove(o.Within(a[0]), o.Rest(a[0], a[1])), "Takes characters out.");
        t.Method("Replace(OldValue As String, NewValue As String) As Object", (o, a) => o.Replace(a[0], a[1]), "Puts another text in the place of one wherever it stands.");
        t.Method("Replace_3(OldValue As String, NewValue As String) As Object", (o, a) => o.Replace(a[0], a[1]), "As Replace.");
        t.Method("Clear As Object", o => o.Remove(0, o.text.Length), "Takes all out.");
        t.Method("EnsureCapacity(Capacity As Long) As Long", (o, a) => o.text.EnsureCapacity(a[0].bits is >= 0 and <= Most ? (int)a[0].bits : throw VbaErrors.Invalid()), "Makes room.");
        t.Create(() => new StringBuilderObject());
        t.Default("ToString");
    });

    readonly StringBuilder text = new();

    public override VbaType Type => Described;

    int Within(in VbaValue index, int least = 0) => index.bits >= 0 && index.bits <= text.Length - least ? (int)index.bits : throw VbaErrors.Invalid();

    int Rest(in VbaValue index, in VbaValue count) => count.bits >= 0 && count.bits <= text.Length - index.bits ? (int)count.bits : throw VbaErrors.Invalid();

    static string Piece(string value, in VbaValue index, in VbaValue count) =>
        index.bits >= 0 && count.bits >= 0 && index.bits + count.bits <= value.Length ? value.Substring((int)index.bits, (int)count.bits) : throw VbaErrors.Invalid();

    StringBuilderObject Add(string value)
    {
        if (text.Length + value.Length > Most)
            throw VbaErrors.Raise(VbaErrors.OutOfMemory);
        text.Append(value);
        return this;
    }

    StringBuilderObject Append(in VbaArguments a)
    {
        var value = a.Region.ToText(a[0]);
        var times = a.Count > 1 && a.Has(1) ? a[1].bits : 1;
        if (times < 0 || times * value.Length > Most)
            throw VbaErrors.Invalid();
        for (var i = 0; i < times; i++)
            Add(value);
        return this;
    }

    StringBuilderObject Insert(in VbaArguments a)
    {
        var (index, value) = (Within(a[0]), a[1].ToText());
        var times = a.Count > 2 && a.Has(2) ? a[2].bits : 1;
        if (times < 0 || times * value.Length > Most - text.Length)
            throw VbaErrors.Invalid();
        text.Insert(index, value, (int)times);
        return this;
    }

    StringBuilderObject Remove(int index, int count)
    {
        text.Remove(index, count);
        return this;
    }

    StringBuilderObject Replace(string old, string value)
    {
        text.Replace(old.Length > 0 ? old : throw VbaErrors.Invalid(), value);
        return this;
    }

    /// <summary>"{0}, {1,5}": the values as VBA writes them, on the right or (less than 0) on the left of so many characters; "{{" is "{".</summary>
    static string Filled(in VbaArguments a, int first)
    {
        var (format, values, region) = (a[first].ToText(), a.From(first + 1), a.Region);
        var made = new StringBuilder();
        for (var i = 0; i < format.Length; i++)
        {
            var c = format[i];
            if (c is '{' or '}' && i + 1 < format.Length && format[i + 1] == c)
            {
                made.Append(c);
                i++;
            }
            else if (c == '{')
            {
                var end = format.IndexOf('}', i);
                var parts = end < 0 ? [] : format[(i + 1)..end].Split(':', 2)[0].Split(',');
                if (parts.Length is not (1 or 2) || !int.TryParse(parts[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var index) || index >= values.Length)
                    throw VbaErrors.Invalid();
                var width = 0;
                if (parts.Length == 2 && !int.TryParse(parts[1], System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out width) || Math.Abs(width) > 10000)
                    throw VbaErrors.Invalid();
                var text = region.ToText(values[index]);
                made.Append(width < 0 ? text.PadRight(-width) : text.PadLeft(width));
                i = end;
            }
            else if (c == '}')
                throw VbaErrors.Invalid();
            else
                made.Append(c);
            if (made.Length > Most)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
        }
        return made.ToString();
    }
}
