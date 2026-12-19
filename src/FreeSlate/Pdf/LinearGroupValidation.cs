namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal void CheckLinearGroups(PdfLinearization header, PdfLinearizationHints hints, Dict[] pages)
    {
        if (physical == null || pages.Length == 0) return;
        var first = hints.Pages[header.FirstPage - 1].Group;
        var primary = header.HintStreams[0];
        int main = (int)Num(trailer.Get("Prev"));
        int catalog = LinearOffset(Catalog.Number ?? -1);
        bool inFront = primary.Offset < catalog;
        bool afterFirst = primary.Offset >= first.Offset + first.Length;
        int startupEnd = inFront || afterFirst ? first.Offset : primary.Offset;
        int frontEnd = physical[Revisions[0].CrossReferenceOffset].End;
        int dataEnd = header.HintStreams.Count == 2 ? header.HintStreams[1].Offset : main;
        if (inFront && Version != "2.0" || primary.Offset < frontEnd ||
            primary.Offset < first.Offset && primary.Offset + primary.Length > first.Offset ||
            primary.Offset >= first.Offset && !afterFirst ||
            afterFirst && !Gap(first.Offset+first.Length, primary.Offset))
            LinearIssue("F.3.6","LinearHintOrder","Place the primary hint stream alongside the document or first-page section.",offset:primary.Offset);
        if (!Gap(first.Offset+first.Length,header.FirstPageEnd))
            LinearIssue("F.3.3","LinearPageBoundary","E must agree with the first-page section in the page offset table.",first.FirstObject);
        if (header.HintStreams.Count == 2 && !Gap(dataEnd + header.HintStreams[1].Length, main))
            LinearIssue("F.3.6","LinearOverflowOrder","The overflow stream must precede the main index.",offset:dataEnd);
        if (!InStartup(catalog))
            LinearIssue("F.3.5","LinearCatalog","The catalog must be in the document-level section.",Catalog.Number);

        bool Gap(int a, int b)
        {
            if (a < 0 || b < a || b > data.Length) return false;
            if (a == b) return true;
            var gap = new Lexer(data,a) { End=b };
            gap.Skip();
            return gap.Position == b;
        }
        bool InStartup(int offset) => offset >= frontEnd && offset < startupEnd &&
            (!inFront || offset >= primary.Offset + primary.Length);
        static bool Within(PdfHintGroup g,int offset) => offset >= g.Offset && offset - g.Offset < g.Length;

        int remaining = 8_000_000;
        int previous = afterFirst ? primary.Offset + primary.Length : header.FirstPageEnd;
        foreach (var page in hints.Pages)
        {
            var group = page.Group;
            bool opening = page.Page == header.FirstPage;
            string section = opening ? "F.3.7" : "F.3.8";
            if (!opening && !Gap(previous, group.Offset))
                LinearIssue(section,"LinearPageOrder","Keep all remaining page groups together in page order.",group.FirstObject);
            if (LinearOffset(group.FirstObject) != group.Offset ||
                index.TryGetValue(group.FirstObject,out var pageLocation) && pageLocation.Container != 0)
                LinearIssue(section,"LinearPageStart","The page object must be the first object of its page section.",group.FirstObject);
            CheckGroup(group, section);
            CheckLinearContent(page,pages[page.Page-1],ref remaining);
            if (!opening) previous = group.Offset + group.Length;
        }
        for (int i=0; i<hints.SharedGroups.Count; i++)
        {
            var group = hints.SharedGroups[i];
            CheckGroup(group,"F.3.9");
            if (i < hints.FirstPageGroupCount) continue;
            if (!Gap(previous,group.Offset))
                LinearIssue("F.3.9","LinearSharedOrder","Shared resource groups must follow the page sections together.",group.FirstObject);
            previous = group.Offset + group.Length;
        }
        // The shared table also describes the nonshared runs of part 6.
        // A shorter, otherwise valid sequence can lose the final objects.
        var openingEnd=hints.SharedGroups[hints.FirstPageGroupCount-1];
        if (openingEnd.FirstObject+openingEnd.ObjectCount!=first.FirstObject+first.ObjectCount ||
            !Gap(openingEnd.Offset+openingEnd.Length,first.Offset+first.Length))
            LinearIssue(HintClause(2),"LinearOpeningCoverage",
                "The opening sequence of shared hints must cover the opening page group.",first.FirstObject);
        void CheckGroup(PdfHintGroup group,string clause)
        {
            if (group.ObjectCount > index.Count || group.Offset + group.Length > dataEnd)
            {
                LinearIssue(clause,"LinearGroupExtent","The declared group exceeds the available objects or their byte range.",group.FirstObject);
                return;
            }
            for (int i=0;i<group.ObjectCount;i++)
            {
                if (--remaining < 0) throw new NotSupportedException("Linearized group visit limit.");
                if ((remaining & 4095) == 0) diagnostics!.Cancellation.ThrowIfCancellationRequested();
                int id = group.FirstObject + i;
                if (!index.TryGetValue(id,out var entry) || entry.Container != 0 ||
                    !Within(group,entry.Offset) || !physical.TryGetValue(entry.Offset,out var boundary) ||
                    boundary.End > group.Offset + group.Length)
                {
                    LinearIssue(clause,"LinearGroupObject","A hint must cover the complete, individually indexed object or its object stream.",id);
                    return;
                }
            }
        }

        // A syntactically readable table can still claim unrelated bytes.
        // Match every supplied interval against physical object boundaries.
        // Thumbnails retain logical page order even when P is nonzero.
        string HintClause(int old) => "F.4."+(Version == "2.0" ? old+1 : old);
        foreach (var (key,group) in hints.DocumentGroups)
            CheckGroup(group,HintClause(key == "T" ? 3 : key is "C" or "V" or "R" ? 5 : 4));
        static bool Contains(PdfHintGroup g,int id) => id >= g.FirstObject && id-g.FirstObject < g.ObjectCount;
        int previousThumb = 0;
        var thumbnailPages = new HashSet<int>();
        foreach (var thumbnail in hints.Thumbnails)
        {
            var group = thumbnail.Group;
            CheckGroup(group,HintClause(3));
            if (group.Offset < previousThumb || !thumbnailPages.Add(thumbnail.Page) ||
                pages[thumbnail.Page-1].Get("Thumb") is not Reference r || !Contains(group,r.Id) &&
                !(hints.DocumentGroups.TryGetValue("T",out var common) && Contains(common,r.Id)))
                LinearIssue(HintClause(3),"LinearThumbnailHint",
                    "Each thumbnail entry must cover the image on its logical page in page order.",group.FirstObject);
            previousThumb = group.Offset+group.Length;
        }
        if (hints.Thumbnails.Count != 0)
            for (int i=0;i<pages.Length;i++)
                if (Resolve(pages[i].Get("Thumb")) != null && !thumbnailPages.Contains(i+1))
                    LinearIssue(HintClause(3),"LinearThumbnailHint",
                        "The thumbnail table misses a page image.",pages[i].Number);

        var auxiliary=new LinearAuxiliaryGraph(this,hints);
        auxiliary.Thumbnails(pages,previous,dataEnd,HintClause(3));
        var rendition = hints.DocumentGroups.GetValueOrDefault("R");
        var referenced = rendition?.SharedIds.Distinct().Select(i=>hints.SharedGroups[i])
            .OrderBy(g=>g.FirstObject).ToArray() ?? [];
        bool InRendition(int id)
        {
            if (rendition == null) return false;
            if (Contains(rendition,id)) return true;
            int lo = 0, hi = referenced.Length;
            while (lo < hi)
            {
                int mid = lo+(hi-lo)/2;
                if (referenced[mid].FirstObject <= id) lo = mid+1;
                else hi = mid;
            }
            return lo != 0 && Contains(referenced[lo-1],id);
        }
        // Stream /Type is optional. A file specification's EF entries also
        // identify embedded streams. F and UF often identify the same object.
        var missingFiles = new HashSet<int>();
        bool fileSpec = false;
        foreach (int id in index.Keys)
        {
            if (--remaining < 0) throw new NotSupportedException("Linearized group visit limit.");
            if ((remaining & 4095) == 0) diagnostics!.Cancellation.ThrowIfCancellationRequested();
            if (cache.GetValueOrDefault(id) is not Dict value) continue;
            if (value.Stream != null && Name(value.Get("Type")) == "EmbeddedFile")
                missingFiles.Add(id);
            if (value.Get("EF") == null || Name(value.Get("Type")) != "Filespec" ||
                Dictionary(value.Get("EF")) is not { } embedded) continue;
            fileSpec = true;
            foreach (var key in new[] { "F", "UF", "DOS", "Mac", "Unix" })
                if (embedded.Get(key) is Reference r &&
                    cache.GetValueOrDefault(r.Id) is Dict { Stream:not null }) missingFiles.Add(r.Id);
        }
        bool fileTable = CheckLinearRequirements(header,pages,fileSpec || missingFiles.Count != 0);
        foreach (var embedded in hints.EmbeddedFiles)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            int id = embedded.StreamObject;
            missingFiles.Remove(id);
            if (embedded.Group != null) CheckGroup(embedded.Group,HintClause(6));
            if (cache.GetValueOrDefault(id) is not Dict { Stream:not null } fileStream ||
                !(embedded.Group != null && Contains(embedded.Group,id) ||
                  embedded.SharedIds.Any(index=>Contains(hints.SharedGroups[index],id))))
                LinearIssue(HintClause(6),"LinearEmbeddedHint",
                    "The embedded stream must be in the local group or one of its declared shared groups.",id);
            else auxiliary.Embedded(embedded,fileStream,HintClause(6));
            if (InRendition(id))
                LinearIssue(HintClause(5),"LinearRenditionHint",
                    "Embedded streams must have their own hints outside the rendition name tree table.",id);
        }

        foreach (int id in missingFiles)
        {
            if (fileTable)
                LinearIssue(HintClause(6),"LinearEmbeddedHint",
                    "The embedded file table omits a file stream.",id);
            if (InRendition(id))
                LinearIssue(HintClause(5),"LinearRenditionHint",
                    "Embedded streams must have their own hints outside the rendition name tree table.",id);
        }

        CheckLinearStartup(InStartup);

        bool Other(int offset) => previous <= offset && offset < dataEnd;
        void AfterPages(object? raw)
        {
            if (raw is Reference r && !Other(LinearOffset(r.Id)))
                LinearIssue("F.3.10","LinearOtherObject","Keep this document-level object after the page and shared sections.",r.Id);
        }
        AfterPages(Catalog.Get("Pages"));
        AfterPages(trailer.Get("Info"));
        foreach (string key in new[]{"Dests","Names","StructTreeRoot","DPartRoot"})
            AfterPages(Catalog.Get(key));
        foreach (var field in Array(Dictionary(Catalog.Get("AcroForm"))?.Get("Fields")))
            if (Name(Dictionary(field)?.Get("Subtype")) != "Widget") AfterPages(field);
        foreach (var thread in Array(Catalog.Get("Threads"))) AfterPages(Dictionary(thread)?.Get("I"));

        if (Dictionary(Catalog.Get("Outlines")) is { } outlines)
        {
            bool open = Name(Catalog.Get("PageMode")) == "UseOutlines";
            CheckLinearOutlines(outlines,open,p => open ? Within(first,p) : Other(p));
        }
        int lastThumb = -1;
        foreach (var page in pages)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            AfterPages(page.Get("Parent"));
            if (page.Get("Thumb") is not Reference thumb) continue;
            int pos = LinearOffset(thumb.Id);
            if (pos < lastThumb || !Other(pos))
                LinearIssue("F.3.10","LinearThumbnailOrder","Place thumbnails in logical page order after the page and shared groups.",thumb.Id);
            lastThumb = pos;
        }
        CheckLinearDependencies(header, hints, pages, InStartup);
    }

    bool CheckLinearRequirements(PdfLinearization header, Dict[] pages, bool hasEmbedded)
    {
        int begin = header.HintStreams[0].Offset;
        if (physical![begin].Object is not { } target || cache.GetValueOrDefault(target.Id) is not Dict primary) return false;
        void Need(string key, bool present)
        {
            if (present && primary.Get(key) == null)
                LinearIssue("F.3.6","LinearMissingTable",$"The primary hint stream lacks the required /{key} table offset.", target.Id);
        }
        var names = Dictionary(Catalog.Get("Names"));
        bool Present(object? value) => Resolve(value) != null;
        Need("T", pages.Any(p=>Present(p.Get("Thumb"))));
        Need("O", Present(Catalog.Get("Outlines")));
        Need("A", Array(Catalog.Get("Threads")).Length != 0);
        Need("E", Present(Catalog.Get("Dests")) || Present(names?.Get("Dests")));
        Need("V", Present(Catalog.Get("AcroForm")));
        Need("I", Present(trailer.Get("Info")));
        Need("C", Present(Catalog.Get("StructTreeRoot")));
        Need("R", Present(names?.Get("Renditions")));
        Need("B", hasEmbedded);
        return Present(primary.Get("B"));
    }

    void CheckLinearOutlines(Dict root, bool open, Func<int,bool> inside)
    {
        int previous = -1;
        var seen = new HashSet<Dict>();
        // Visible preorder first. Then return to the hidden subtrees in the
        // order in which an entirely expanded outline would expose them.
        var deferred = new List<Dict>();
        var pending = new Stack<Dict>();
        void Visit(Dict start, bool visible)
        {
            pending.Push(start);
            while (pending.TryPop(out var node))
            {
                if (!seen.Add(node)) continue;
                diagnostics!.Cancellation.ThrowIfCancellationRequested();
                int at = LinearOffset(node.Number ?? -1);
                if (!inside(at) || !open && at < previous)
                    LinearIssue(open ? "F.3.7" : "F.3.10","LinearOutlineOrder","Check the section and display order of the outline hierarchy.",node.Number);
                previous = at;
                if (Dictionary(node.Get("Next")) is { } next) pending.Push(next);
                if (Dictionary(node.Get("First")) is { } child)
                {
                    if (visible && Num(node.Get("Count")) < 0) deferred.Add(child);
                    else pending.Push(child);
                }
            }
        }
        Visit(root,true);
        foreach (var child in deferred) Visit(child,false);
    }
}
