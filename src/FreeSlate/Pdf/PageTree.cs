namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 7.7.3. Keep a cursor into each ancestor's Kids, never a copy of
    // pending siblings or a chain of CLR calls. An arbitrarily skewed tree
    // costs the same visit budget as a flat tree of the same size. Count
    // is a claim to be checked on exit, never an allocation or loop bound.
    readonly record struct PageBranch<T>(Dict Node, object?[] Kids, int Next, T State);

    internal void WalkPageTree<T>(object? root, T initial,
        Func<object?, Dict, Dict?, object?[]?, T, T> enter,
        Action<Dict,T>? leave = null, Action<object?,Dict?>? invalid = null,
        HashSet<Dict>? seen = null)
    {
        seen ??= [];
        var path = new Stack<PageBranch<T>>();
        int remaining = 1_000_000;
        object? node = root;
        for (;;)
        {
            diagnostics?.Cancellation.ThrowIfCancellationRequested();
            if (--remaining < 0 || seen.Count >= 250_000)
                throw new InvalidDataException("PDF page tree limit.");
            var d = Dictionary(node);
            if (d == null || !seen.Add(d))
            {
                if (invalid != null) invalid(node,d);
                else throw new InvalidDataException(d == null
                    ? "Missing page tree node." : "Cycle or duplicate in PDF page tree.");
            }
            else
            {
                var value = Resolve(d.Get("Kids"));
                object?[]? kids = value == null && Name(d.Get("Type")) != "Pages"
                    ? null : value as object?[] ?? [];
                bool child = path.TryPeek(out var ancestor);
                var state = enter(node, d, child ? ancestor.Node : null, kids, child ? ancestor.State : initial);
                if (kids != null) path.Push(new(d,kids,0,state));
            }

            while (true)
            {
                if (!path.TryPop(out var branch)) return;
                if (branch.Next < branch.Kids.Length)
                {
                    node = branch.Kids[branch.Next];
                    path.Push(branch with { Next = branch.Next + 1 });
                    break;
                }
                leave?.Invoke(branch.Node,branch.State);
            }
        }
    }

    // Only the validator needs this projection. Always retain the stored
    // sequence, also when the document will display generated XFA pages.
    readonly List<(Dict Page, Dict? Resources)> validatedPages = [];
}
