namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal int EmbeddedLength(int count) => security?.EmbeddedLength(count) ?? count;

    // 7.9.6. Compare unencrypted key bytes. Set Limits at every non-root level
    // and keep the depth logarithmic. Name tree values may be indirect.
    internal static Dict MakeNameTree(ObjectPlan plan, IEnumerable<(byte[] Key, object Value)> input, Dict? original = null)
        => MakeTree(plan,input,"Names",static (a,b) => a.AsSpan().SequenceCompareTo(b),original);

    internal static Dict MakeNumberTree(ObjectPlan plan,IEnumerable<(int Key, object Value)> input)
        => MakeTree(plan,input,"Nums",static (a,b) => a.CompareTo(b),null);

    static Dict MakeTree<T>(ObjectPlan plan,IEnumerable<(T Key,object Value)> input,string field,
        Comparison<T> compare,Dict? original) where T : notnull
    {
        const int fanout = 64;
        var pairs = input.ToArray();
        System.Array.Sort(pairs, (a,b) => compare(a.Key,b.Key));
        for (int i = 1; i < pairs.Length; i++)
            if (compare(pairs[i-1].Key,pairs[i].Key) == 0)
                throw new InvalidDataException("Duplicate PDF lookup tree key.");
        var root = ObjectPlan.Copy(original, "Limits", field, "Kids");
        object[] Values(int first, int end)
        {
            var result = new object[(end - first) * 2];
            for (int i = first; i < end; i++)
            {
                result[(i - first) * 2] = pairs[i].Key;
                object value = pairs[i].Value;
                result[(i - first) * 2 + 1] = value is Dict or object?[] or byte[] ? plan.Add(value) : value;
            }
            return result;
        }
        if (pairs.Length <= fanout)
        {
            root[field] = Values(0, pairs.Length);
            return root;
        }
        var level = new List<(int Start, int End, Reference Ref)>();
        void Add(int start, int end, Dict node)
        {
            node["Limits"] = new object[] { pairs[start].Key, pairs[end - 1].Key };
            level.Add((start, end, plan.Add(node)));
        }
        for (int i = 0; i < pairs.Length; i += fanout)
        {
            int end = Math.Min(pairs.Length, i + fanout);
            Add(i, end, new Dict { [field] = Values(i,end) });
        }
        while (level.Count > fanout)
        {
            var previous = level;
            level = [];
            foreach (var group in previous.Chunk(fanout))
                Add(group[0].Start, group[^1].End, new Dict { ["Kids"] = group.Select(x => (object)x.Ref).ToArray() });
        }
        root["Kids"] = level.Select(x => (object)x.Ref).ToArray();
        return root;
    }
}

sealed partial class Security
{
    internal int EmbeddedLength(int count) => embeddedFiles.Method switch
    {
        "AESV2" or "AESV3" => checked((count / 16 + 2) * 16),
        "AESV4" => checked(count + 28),
        _ => count
    };
}
