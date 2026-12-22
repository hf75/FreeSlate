using System.Collections;
using System.Diagnostics.CodeAnalysis;

namespace FreeSlate.Xlsx.Cells;

/// <summary>
/// What few cells of a sheet have, by the cells' keys (see Grid.Key). The items are not changed but exchanged for
/// others, so that a copy of the map keeps what it held.
/// </summary>
sealed class CellMap<T> : IReadOnlyCollection<KeyValuePair<long, T>>
    where T : class
{
    Dictionary<long, T> items = [];
    Dictionary<long, T>? copy;

    public int Count => items.Count;

    public Dictionary<long, T>.ValueCollection Values => items.Values;

    public T this[long key]
    {
        get => items[key];
        set
        {
            copy = null;
            items[key] = value;
        }
    }

    public bool TryGetValue(long key, [MaybeNullWhen(false)] out T item) => items.TryGetValue(key, out item);

    public T? GetValueOrDefault(long key) => items.GetValueOrDefault(key);

    public bool Remove(long key) => Remove(key, out _);

    public bool Remove(long key, [MaybeNullWhen(false)] out T item)
    {
        if (!items.TryGetValue(key, out item))
            return false;
        copy = null;
        items.Remove(key);
        return true;
    }

    public void Clear()
    {
        if (items.Count == 0)
            return;
        copy = null;
        items.Clear();
    }

    public Dictionary<long, T>.Enumerator GetEnumerator() => items.GetEnumerator();

    IEnumerator<KeyValuePair<long, T>> IEnumerable<KeyValuePair<long, T>>.GetEnumerator() => items.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => items.GetEnumerator();

    /// <summary>What the map holds now, to be kept: the same copy as long as nothing changes.</summary>
    public IReadOnlyDictionary<long, T> Copy() => copy ??= new Dictionary<long, T>(items);

    /// <summary>Gives the map what a copy of it kept.</summary>
    public void Restore(IReadOnlyDictionary<long, T> kept)
    {
        if (ReferenceEquals(kept, copy))
            return;
        items = new Dictionary<long, T>(kept);
        copy = (Dictionary<long, T>)kept;
    }
}
