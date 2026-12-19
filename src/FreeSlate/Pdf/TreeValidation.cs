namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 12.4.2, Tables 159 and 161. A missing style intentionally produces
    // prefix-only labels, including an empty label when the prefix is absent.
    void CheckPageLabel(double index, object? value)
    {
        var report = diagnostics!;
        void Error(string code, string detail) => report.Add("12.4.2", code, detail);
        if (index < 0 || index >= storedPageCount)
            Error("PageLabelIndex", "A labelling range must begin at an existing zero-based page index.");
        if (Dictionary(value) is not { Stream: null } definition)
        {
            Error("PageLabelDictionary", "A page labelling range requires a dictionary.");
            return;
        }
        var saved = report.ObjectNumber;
        report.ObjectNumber = definition.Number ?? saved;
        try
        {
            if (Resolve(definition.Get("Type")) is not (null or "PageLabel"))
                Error("PageLabelType", "Expected Type PageLabel.");
            if (Resolve(definition.Get("S")) is not (null or "D" or "R" or "r" or "A" or "a"))
                Error("PageLabelStyle", "Expected one of the five page numbering styles.");
            if (Resolve(definition.Get("St")) is { } start && (!IsInteger(start) || (double)start < 1))
                Error("PageLabelStart", "The first number must be a positive integer.");
            var raw = Resolve(definition.Get("P"));
            if (raw is byte[] prefix) CheckedText(prefix);
            else if (raw != null)
                Error("PageLabelPrefix", "A page label prefix must be a text string.");
        }
        finally { report.ObjectNumber = saved; }
    }

    // 7.9.6 and 7.9.7. Keys in a name tree are byte strings, even if a
    // consumer subsequently interprets them as Unicode text.
    internal void CheckLookupTrees(CancellationToken token)
    {
        if (Resolve(Catalog.Get("Names")) is { } names)
        {
            if (names is not Dict { Stream: null } directory)
                Violation("7.7.4", "NamesDictionary", "The catalog Names entry must be a dictionary.");
            else
                foreach (string key in new[] { "Dests", "AP", "JavaScript", "Pages", "Templates", "IDS", "URLS",
                    "EmbeddedFiles", "AlternatePresentations", "Renditions" })
                    Check(directory.Get(key), false, key);
        }
        Check(Catalog.Get("PageLabels"), true, "PageLabels");
        if (Dictionary(Catalog.Get("StructTreeRoot")) is { } structure)
        {
            Check(structure.Get("IDTree"), false, "IDTree");
            Check(structure.Get("ParentTree"), true, "ParentTree");
        }

        void Check(object? source, bool numeric, string label) =>
            CheckLookupTree(source, numeric, label, token);
    }

    // A privacy audit needs the same ordering and Limits checks as
    // validation. Reject ambiguity before obtaining external evidence.
    internal void CheckEmbeddedKeys(object source,Action<byte[],object?> inspect,CancellationToken token) =>
        CheckLookupTree(source,false,"EmbeddedFiles",token,inspect);

    void CheckLookupTree(object? source, bool numeric, string label, CancellationToken token,
        Action<byte[],object?>? inspect=null)
    {
        if (Resolve(source) is not { } root) return;
        var report = inspect==null ? diagnostics! : new PdfDiagnostics();
        string clause = numeric ? "7.9.7" : "7.9.6";
        string field = numeric ? "Nums" : "Names";
        long budget = Limit;
        object? previous = null;
        void Error(string code, string message)
        {
            if (inspect!=null) throw new InvalidDataException("Invalid embedded file key tree.");
            report.Add(clause, code, $"{label}: {message}");
        }
        bool Key(object? key) => numeric ? IsInteger(key) : key is byte[];
        int Compare(object left, object right)
        {
            if (numeric) return ExactValue(left).CompareTo(ExactValue(right));
            byte[] a = (byte[])left, b = (byte[])right;
            if ((budget -= Math.Min(a.Length, b.Length)) < 0)
                throw new InvalidDataException("PDF name tree comparison limit.");
            return a.AsSpan().SequenceCompareTo(b);
        }

        int? saved = report.ObjectNumber;
        int remaining = 1_000_000;
        var ancestors = new Stack<object?>();
        object? first = null;
        void Invalid(object? raw,int? parent)
        {
            report.ObjectNumber = parent ?? saved;
            if (raw is not Reference && ancestors.Count != 0)
                Error("TreeKids", "Each child must be an indirect reference.");
            else Error("TreeNode", "Invalid, repeated or cyclic node.");
        }

        try
        {
            foreach (var step in LookupNodes(root,Invalid,leave:true,indirect:true,token:token))
            {
                var node = step.Node;
                report.ObjectNumber = step.Owner ?? saved;
                if (step.Leaving)
                {
                    var limits = Resolve(node.Get("Limits"));
                    if (step.Root)
                    {
                        if (limits != null) Error("TreeRootLimits", "Only non-root nodes have Limits.");
                        if (label == "PageLabels" && first is not 0.0)
                            report.Add("12.4.2", "FirstPageLabel", "PageLabels must contain a label starting at page index zero.");
                    }
                    else if (limits is not object?[] { Length: 2 } bounds ||
                        Resolve(bounds[0]) is not { } low || Resolve(bounds[1]) is not { } high ||
                        !Key(low) || !Key(high) || first == null || previous == null ||
                        Compare(low, first) != 0 || Compare(high, previous) != 0)
                        Error("TreeLimits", "Limits must match the least and greatest keys in this subtree.");
                    first = ancestors.Pop() ?? first;
                    continue;
                }

                ancestors.Push(first);
                first = null;
                var kids = Resolve(node.Get("Kids"));
                var values = Resolve(node.Get(field));
                if ((kids == null) == (values == null) || Resolve(node.Get(numeric ? "Names" : "Nums")) != null)
                    Error("TreeShape", $"Expected either Kids or {field}.");
                if (kids != null)
                {
                    if (kids is not object?[] { Length: > 0 })
                        Error("TreeKids", "Kids must be a non-empty array of indirect references.");
                    continue;
                }
                if (values == null) continue;
                if (values is not object?[] pairs || pairs.Length % 2 != 0 || inspect!=null && pairs.Length==0)
                {
                    Error("TreePairs", $"Expected an array of key-value pairs in {field}.");
                    continue;
                }

                for (int i = 0; i < pairs.Length; i += 2)
                {
                    token.ThrowIfCancellationRequested();
                    if (--remaining < 0) throw new InvalidDataException("PDF lookup tree pair limit.");
                    var key = Resolve(pairs[i]);
                    if (key == null || !Key(key))
                    {
                        Error("TreeKey", numeric ? "Expected an integer key." : "Expected a byte string key.");
                        continue;
                    }
                    if (previous != null && Compare(previous, key) >= 0)
                        Error("TreeOrder", "Keys must increase strictly across the entire tree.");
                    var value = pairs[i+1];
                    if (inspect!=null)
                    {
                        inspect((byte[])key,value);
                        first ??= key;
                        previous = key;
                        continue;
                    }
                    if (value is Dict or object?[] or byte[])
                        report.Advise("TreeCompositeValue","Prefer indirect references for tree dictionaries, arrays and strings.",clause:clause);
                    else if (value is Reference && Resolve(value) is null or double or bool or string)
                        report.Advise("TreeSimpleValue","Prefer direct values for simple tree entries.",clause:clause);
                    if (label == "PageLabels") CheckPageLabel((double)key, value);
                    if (key is byte[] bytes) CheckDirectoryValue(label, bytes, value);
                    first ??= key;
                    previous = key;
                }
            }
        }
        finally { report.ObjectNumber = saved; }
    }
}
