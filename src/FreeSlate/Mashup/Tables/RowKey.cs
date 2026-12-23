namespace FreeSlate.Mashup;

/// <summary>What stands in some cells of a row, as a key: the rows of a group, of a join, those that are alike.</summary>
readonly struct RowKey(MValue? only, MValue[]? several, int hash)
{
    readonly int hash = hash;

    /// <summary>The value of a key of one cell; null for others.</summary>
    public MValue? Only { get; } = only;

    /// <summary>The values of a key of none or several cells; null for one of one cell.</summary>
    public MValue[]? Several { get; } = several;

    public MValue[] Values => Several ?? [Only!];

    /// <summary>Keys of some cells: each has something that says which values are the same.</summary>
    /// <param name="cells">What gives the values of a row.</param>
    /// <param name="equalities">For each of them what compares it; null for the operator =.</param>
    public sealed class Maker(Func<MRecord, MValue>[] cells, IEqualityComparer<MValue>?[]? equalities = null) : IEqualityComparer<RowKey>
    {
        readonly IEqualityComparer<MValue>[] equalities = Array.ConvertAll(equalities ?? new IEqualityComparer<MValue>?[cells.Length], e => e ?? ValueEquality.Default);

        public Maker(int[] places)
            : this(Array.ConvertAll<int, Func<MRecord, MValue>>(places, place => row => row[place].Value))
        {
        }

        public RowKey Of(MRecord row)
        {
            if (cells.Length == 1)
            {
                var only = cells[0](row);
                return new RowKey(only, null, equalities[0].GetHashCode(only));
            }
            var values = new MValue[cells.Length];
            var hash = new HashCode();
            for (var i = 0; i < values.Length; i++)
            {
                values[i] = cells[i](row);
                hash.Add(equalities[i].GetHashCode(values[i]));
            }
            return new RowKey(null, values, hash.ToHashCode());
        }

        public bool Equals(RowKey a, RowKey b)
        {
            if (a.hash != b.hash)
                return false;
            if (cells.Length == 1)
                return equalities[0].Equals(a.Only!, b.Only!);
            for (var i = 0; i < cells.Length; i++)
            {
                if (!equalities[i].Equals(a.Several![i], b.Several![i]))
                    return false;
            }
            return true;
        }

        public int GetHashCode(RowKey key) => key.hash;
    }
}
