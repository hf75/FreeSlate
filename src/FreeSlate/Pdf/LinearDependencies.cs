namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Do not infer ownership by searching for reference-like bytes. The
    // authoritative graph consists of direct values and resolved objects.
    void CheckLinearDependencies(PdfLinearization header, PdfLinearizationHints hints, Dict[] pages, Func<int,bool> startup)
    {
        int work = 0;
        var starts = hints.SharedGroups.Select(g => g.Offset).ToArray();
        var beads = new HashSet<int>();
        var pagesById = new Dictionary<int,Dict>();
        foreach (var page in pages)
        {
            if (page.Number is int pageId) pagesById[pageId] = page;
            foreach (var bead in Array(page.Get("B")).OfType<Reference>())
            {
                beads.Add(bead.Id);
                if (Dictionary(bead) is { } d && d.Get("T") is not Reference)
                    LinearIssue("F.3.7","LinearBeadThread","Every bead in a linearized PDF must identify its thread.",bead.Id);
            }
        }
        foreach (var raw in Array(Catalog.Get("Threads")))
        {
            if (Dictionary(raw) is not { } thread) continue;
            var chain = new HashSet<int>();
            object? item = thread.Get("F");
            while (item is Reference bead && chain.Add(bead.Id) && Dictionary(bead) is { } d)
            {
                Step();
                if (d.Get("P") is not Reference owner || !pagesById.TryGetValue(owner.Id,out var page) ||
                    !Array(page.Get("B")).Contains(bead))
                    LinearIssue("F.3.7","LinearPageBeads","The owning page must list each of its article beads.",bead.Id);
                if (Dictionary(d.Get("T")) != thread)
                    LinearIssue("F.3.7","LinearBeadThread","Every bead in a linearized PDF must identify its thread.",bead.Id);
                item = d.Get("N");
            }
        }
        void Step()
        {
            if (++work > 8000000) throw new NotSupportedException("Linearized dependency limit.");
            if ((work & 4095) == 0) diagnostics!.Cancellation.ThrowIfCancellationRequested();
        }

        // F.3.7 and F.3.10 override ordinary page inheritance. A page
        // fetched in isolation cannot rely on its parent tree for geometry
        // or resources. An indirect value stored on the leaf is fine.
        var inherited = new Dictionary<Dict,(bool Crop,bool Rotation)>();
        void CheckLeaf(Dict page, bool first)
        {
            string? missing = null;
            bool needCrop = Resolve(page.Get("CropBox")) == null;
            bool needRotation = Resolve(page.Get("Rotate")) == null;
            if (Resolve(page.Get("MediaBox")) == null) missing = "MediaBox";
            else if (Resolve(page.Get("Resources")) == null) missing = "Resources";
            else if (needCrop || needRotation)
            {
                var node = Dictionary(page.Get("Parent"));
                var path = new Stack<Dict>();
                while (node != null && inherited.TryAdd(node,default))
                {
                    Step();
                    path.Push(node);
                    node = Dictionary(node.Get("Parent"));
                }
                var above = node == null ? default : inherited[node];
                while (path.TryPop(out var branch))
                {
                    above.Crop |= Resolve(branch.Get("CropBox")) != null;
                    above.Rotation |= Resolve(branch.Get("Rotate")) != null;
                    inherited[branch] = above;
                }
                if (needCrop && above.Crop) missing = "CropBox";
                else if (needRotation && above.Rotation) missing = "Rotate";
            }
            if (missing != null)
                LinearIssue(first ? "F.3.7" : "F.3.10","LinearPageAttribute",
                    $"A linearized page must supply {missing} on the page itself.",page.Number);
        }

        for (int i=0; i<pages.Length; i++)
        {
            var page = pages[i];
            var group = hints.Pages[i].Group;
            bool first = i == header.FirstPage-1;
            CheckLeaf(page,first);
            var shared = group.SharedIds.ToHashSet();
            var visited = new HashSet<int>();
            var queue = new Stack<Reference>();
            foreach (var (key,value) in page)
            {
                if (key is "Parent" or "DPart" or "Thumb") continue;
                Enqueue(value);
            }
            // CheckLinearOutlines checks the hierarchy itself. Its SE targets
            // live with the logical structure in part 9, even for UseOutlines.
            // Following them here would pull the entire structure tree and
            // the annotations of other pages into the opening page group.
            void Enqueue(object? value)
            {
                foreach (var r in StoredReferences(value))
                {
                    Step();
                    if (visited.Add(r.Id)) queue.Push(r);
                }
            }
            while (queue.TryPop(out var r))
            {
                if (!cache.TryGetValue(r.Id,out var resolved)) continue;
                object? value = StoredValue(r.Id,resolved);
                if (value is Dict obj && obj.Get("Type") is "Page" or "Pages" or "DPart" or "DPartRoot") continue;
                int at = LinearOffset(r.Id);
                if (!startup(at) && (at < group.Offset || at - group.Offset >= group.Length))
                {
                    int id = System.Array.BinarySearch(starts,at);
                    if (id < 0) id = ~id - 1;
                    if (first || id < 0 || !shared.Contains(id) ||
                        at - starts[id] >= hints.SharedGroups[id].Length)
                        LinearIssue(first ? "F.3.7" : "F.3.8","LinearDependency",
                            $"Page {i+1} depends on an object outside its group and its shared hints.",r.Id);
                }
                if (startup(at)) continue;
                if (value is Dict dict)
                {
                    foreach (var (key,child) in dict)
                    {
                        if (beads.Contains(r.Id) && key is "T" or "V" or "N" or "P") continue;
                        if (key=="Parent" && dict.Get("Subtype") is "Widget") continue;
                        Enqueue(child);
                    }
                }
                else Enqueue(value);
            }
        }
    }
}
