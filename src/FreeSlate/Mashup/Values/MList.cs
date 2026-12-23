using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Mashup;

/// <summary>
/// A list: items in an order. It may be a stream: then its items are worked out as somebody goes through them, each time
/// anew, and nothing is kept, so a list may be longer than memory or have no end. Asking a stream for an item by its
/// place makes it keep what it has worked out from then on.
/// </summary>
/// <remarks>Whatever gives items without an end looks now and then whether the run was cancelled.</remarks>
public abstract class MList : MValue
{
    MMarks? marks;

    public static MList Empty { get; } = new Fixed([]);

    /// <summary>A list of items that are there.</summary>
    /// <param name="items">Their values or what will give them; the list keeps the array.</param>
    public static MList Of(params MReference[] items)
    {
        ArgumentNullException.ThrowIfNull(items);
        return items.Length == 0 ? Empty : new Fixed(items);
    }

    /// <summary>A list whose items are worked out as somebody goes through them.</summary>
    /// <param name="items">Begins anew each time it is called.</param>
    public static MList Stream(Func<IEnumerable<MReference>> items)
    {
        ArgumentNullException.ThrowIfNull(items);
        return new Streamed(items);
    }

    internal static MList OfTexts(IEnumerable<string> texts) => Of([.. texts.Select(MText.Of)]);

    /// <summary>Whole numbers in a row, none of which is kept.</summary>
    internal static MList Range(long first, long count, CancellationToken cancel) => count <= 0 ? Empty : new Numbers(first, count, cancel);

    /// <summary>Goes through the items from the first on; none is evaluated by that.</summary>
    public abstract IEnumerable<MReference> Items { get; }

    /// <summary>Whether the number of items is known without going through them.</summary>
    public virtual bool TryCount(out long count)
    {
        count = 0;
        return false;
    }

    /// <summary>The number of items; a stream is gone through for it.</summary>
    public virtual long Count
    {
        get
        {
            if (TryCount(out var count))
                return count;
            foreach (var _ in Items)
                count++;
            return count;
        }
    }

    /// <summary>The item at a place, not evaluated; null where the list ends before it.</summary>
    public abstract MReference? At(int index);

    /// <summary>
    /// How many items a list may have that is held as a whole, to be sorted or looked into by place. A few letters write
    /// a longer one ({1..9000000000}); going through it takes no memory, but holding it would take all there is.
    /// </summary>
    const int Most = 1 << 26;

    /// <summary>All items at once.</summary>
    internal virtual MReference[] ToArray()
    {
        if (TryCount(out var known) && known > Most)
            throw TooLong();
        var all = new List<MReference>((int)known);
        foreach (var item in Items)
            Hold(all, item);
        return [.. all];
    }

    static void Hold(List<MReference> all, MReference item)
    {
        if (all.Count == Most)
            throw TooLong();
        all.Add(item);
    }

    static MException TooLong() => MException.Expression($"A list with more than {Most} items cannot be held as a whole.");

    /// <summary>The values of all items.</summary>
    internal IEnumerable<MValue> Values
    {
        get
        {
            foreach (var item in Items)
                yield return item.Value;
        }
    }

    public override MKind Kind => MKind.List;

    protected override MType PlainType => MType.List;

    /// <summary>The type of the items, as the list's type says it.</summary>
    internal MType ItemType => (Type as MListType)?.Item ?? MType.Any;

    internal override MMarks? Marks => marks;

    internal override MValue Marked(MMarks? marks)
    {
        var other = (MList)MemberwiseClone();
        other.marks = marks;
        return other;
    }

    internal MList Typed(MType? item) => item == null || item.Same(MType.Any) ? this : (MList)WithType(MListType.Of(item));

    sealed class Fixed(MReference[] items) : MList
    {
        public override IEnumerable<MReference> Items => items;

        public override bool TryCount(out long count)
        {
            count = items.Length;
            return true;
        }

        public override MReference? At(int index) => (uint)index < (uint)items.Length ? items[index] : null;

        internal override MReference[] ToArray() => items;
    }

    sealed class Numbers(long first, long count, CancellationToken cancel) : MList
    {
        public override IEnumerable<MReference> Items
        {
            get
            {
                for (long i = 0; i < count; i++)
                {
                    if ((i & 0xFFF) == 0xFFF)
                        cancel.ThrowIfCancellationRequested();
                    yield return MNumber.Of(first + i);
                }
            }
        }

        public override bool TryCount(out long length)
        {
            length = count;
            return true;
        }

        public override MReference? At(int index) => index >= 0 && index < count ? MNumber.Of(first + index) : null;
    }

    /// <summary>A stream whose type is found when somebody asks for it: a list where nothing is known of the items.</summary>
    internal static MList Stream(Func<IEnumerable<MReference>> items, Func<MType> type) => new Streamed(items) { type = new Lazy<MType>(type) };

    sealed class Streamed(Func<IEnumerable<MReference>> items) : MList
    {
        internal Lazy<MType>? type;

        protected override MType PlainType => type?.Value ?? base.PlainType;

        /// <summary>What was worked out since an item was asked for by its place; shared by all copies of the list.</summary>
        sealed class Kept(IEnumerable<MReference> source)
        {
            readonly List<MReference> items = [];
            IEnumerator<MReference>? rest = source.GetEnumerator();

            public bool Reach(int index, [NotNullWhen(true)] out MReference? item)
            {
                while (rest != null && items.Count <= index)
                {
                    if (rest.MoveNext())
                        Hold(items, rest.Current);
                    else
                    {
                        rest.Dispose();
                        rest = null;
                    }
                }
                item = index < items.Count ? items[index] : null;
                return item != null;
            }

            public bool IsWhole => rest == null;
            public int Count => items.Count;
        }

        readonly Kept?[] kept = new Kept?[1];

        public override IEnumerable<MReference> Items => kept[0] is { } all ? Again(all) : items();

        static IEnumerable<MReference> Again(Kept kept)
        {
            for (var i = 0; kept.Reach(i, out var item); i++)
                yield return item;
        }

        public override bool TryCount(out long count)
        {
            count = kept[0] is { IsWhole: true } all ? all.Count : 0;
            return count > 0 || kept[0] is { IsWhole: true };
        }

        public override MReference? At(int index) => index >= 0 && (kept[0] ??= new Kept(items())).Reach(index, out var item) ? item : null;
    }
}
