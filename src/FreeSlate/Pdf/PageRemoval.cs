using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>What a document says about pages that leave it: the places that lead to them, their fields, tags
    /// and articles. Destinations are read as the document has them before the change. Fields can also leave alone, or
    /// get another name.</summary>
    sealed partial class PageRemoval
    {
        readonly PdfDocument doc;
        readonly PdfFile file;
        readonly PdfFile.PlannedObjects objects;
        readonly Reference catalog;
        readonly HashSet<int> gone;
        readonly CancellationToken token;
        // The annotations and fields that go with the pages.
        IReadOnlySet<Reference> lost = new HashSet<Reference>();
        readonly PdfFile.FormEditor form;
        int remaining = 10_000_000;

        internal PageRemoval(PdfDocument doc,PdfFile.PlannedObjects objects,HashSet<int> gone,CancellationToken token)
        {
            (this.doc,this.objects,this.gone,this.token) = (doc,objects,gone,token);
            file = doc.file;
            catalog = file.ReferenceTo(file.Catalog);
            form = new(objects,catalog);
        }

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("PDF page removal limit.");
            if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
        }

        internal void Run()
        {
            var pages = gone.Order().ToDictionary(n => file.ReferenceTo(doc.pages[n-1].Page),n => doc.pages[n-1].Resources);
            var notes = Annotations(goes:true);
            // An annotation belongs to one page. In a damaged file it can stand on another one as well.
            notes.ExceptWith(Annotations(goes:false));
            if (PdfFile.StructureEditor.Open(objects,catalog) is { } tags)
            {
                tags.RemovePages(pages,notes);
                tags.Write();
            }
            lost = form.RemoveWidgets(notes);
            SettlePages();
            SettleBookmarks();
            SettleNames();
            SettleArticles(pages.Keys.ToHashSet());
            foreach (var r in notes) objects.Erase(r);
            foreach (var r in pages.Keys) objects.Erase(r);
        }

        HashSet<Reference> Annotations(bool goes)
        {
            var result = new HashSet<Reference>();
            for (int n = 1; n <= doc.pages.Count; n++)
            {
                if (gone.Contains(n) != goes) continue;
                Charge();
                foreach (var item in file.Array(doc.pages[n-1].Page.Get("Annots")))
                    if (item is Reference r && file.Dictionary(r) != null) result.Add(objects.Final(r));
            }
            return result;
        }

        bool Lost(PdfDestination? target) => target != null && gone.Contains(target.Page);
        // An annotation or field can also be given by the name of the field.
        bool Lost(object? raw) => raw is Reference r && lost.Contains(objects.Final(r)) || objects.Resolve(raw) is byte[] name && form.HasLost(name);

        // 12.6.4. Whether an action leads to nothing any more. One for several fields or annotations forgets those that are gone.
        bool Settle(Dict action,Dict change)
        {
            if (renamed != null)
            {
                Rename(action,change);
                return false;
            }
            switch (objects.Name(action.Get("S")))
            {
                case "GoTo" or "GoToDp":
                    if (action.Get("SD") is { } place && objects.Resolve(objects.Array(place).FirstOrDefault()) == null) change["SD"] = null;
                    return Lost(doc.ActionDestination(action,null));
                case "Rendition": return Lost(action.Get("AN"));
                case "Movie": return Lost(action.Get("Annotation"));
                case "GoTo3DView" or "RichMediaExecute": return Lost(action.Get("TA"));
                case "Hide": return Lost(action.Get("T")) || Fewer("T");
                case "ResetForm" or "SubmitForm":
                    if (!Fewer("Fields")) return false;
                    int flags = (int)(objects.Number(action.Get("Flags")) ?? 0);
                    if ((flags & 1) == 0) return true;
                    // Without the fields it left out it concerns all of them.
                    (change["Fields"],change["Flags"]) = (null,flags & ~1);
                    return false;
                default: return false;
            }

            // True where none is left.
            bool Fewer(string key)
            {
                if (objects.Resolve(action.Get(key)) is not object?[] items) return false;
                var rest = items.Where(i => !Lost(i)).ToArray();
                if (rest.Length != items.Length) change[key] = rest;
                return rest.Length == 0 && items.Length != 0;
            }
        }

        // 12.6. An action that leads to one of the pages drops out of its sequence. Null if nothing is left of it.
        object? Settle(object? raw,int depth = 0)
        {
            Charge();
            if (depth > 48 || objects.Dictionary(raw) is not { Stream:null } action) return raw;
            var next = action.Get("Next");
            object? rest = next;
            if (objects.Resolve(next) is object?[] several)
            {
                var kept = new List<object?>();
                foreach (var item in several)
                    if (Settle(item,depth+1) is { } left) kept.Add(left);
                if (kept.Count != several.Length || kept.Where((k,i) => !ReferenceEquals(k,several[i]) && !Equals(k,several[i])).Any())
                    rest = kept.Count == 0 ? null : kept.ToArray();
            }
            else if (next != null) rest = Settle(next,depth+1);
            var change = new Dict();
            if (Settle(action,change)) return objects.Following(rest);
            if (!ReferenceEquals(rest,next) && !Equals(rest,next)) change["Next"] = rest;
            if (change.Count == 0) return raw;
            if (raw is Reference r)
            {
                foreach (var (key,value) in change) objects.Set(r,key,value);
                return raw;
            }
            var copy = ObjectPlan.Copy(action);
            foreach (var (key,value) in change)
                if (value == null) copy.Remove(key);
                else copy[key] = value;
            return copy;
        }

        // Whether anything is left of an object's own action.
        bool SettleAction(Reference owner,string key)
        {
            var raw = objects.Dictionary(owner)!.Get(key);
            if (raw == null) return true;
            var next = Settle(raw);
            if (!ReferenceEquals(next,raw) && !Equals(next,raw)) objects.Set(owner,key,next);
            return next != null;
        }

        // 12.6.3. What happens on events.
        void SettleEvents(Reference owner)
        {
            if (objects.Dictionary(objects.Dictionary(owner)!.Get("AA")) is not { Stream:null } events) return;
            Dict? copy = null;
            foreach (var (name,raw) in events.ToArray())
            {
                var next = Settle(raw);
                if (ReferenceEquals(next,raw) || Equals(next,raw)) continue;
                copy ??= ObjectPlan.Copy(events);
                if (next == null) copy.Remove(name);
                else copy[name] = next;
            }
            if (copy != null) objects.Set(owner,"AA",copy.Count == 0 ? null : copy);
        }

        // The pages that stay: links that lead nowhere any more go, the plates of a separated page are fewer.
        void SettlePages()
        {
            var unlinked = new List<Reference>();
            for (int n = 1; n <= doc.pages.Count; n++)
            {
                if (gone.Contains(n)) continue;
                Charge();
                var source = doc.pages[n-1].Page;
                var page = file.ReferenceTo(source);
                SettleEvents(page);
                if (file.Dictionary(source.Get("SeparationInfo")) is { Stream:null } plates && file.Array(plates.Get("Pages")) is { Length:>0 } all)
                {
                    var rest = all.Where(p => !(file.Dictionary(p) is { } plate && doc.numbers.TryGetValue(plate,out int at) && gone.Contains(at))).ToArray();
                    if (rest.Length != all.Length)
                    {
                        var next = ObjectPlan.Copy(plates);
                        next["Pages"] = rest;
                        objects.Set(page,"SeparationInfo",rest.Length < 2 ? null : next);
                    }
                }
                var items = objects.Array(objects.Dictionary(page)!.Get("Annots"));
                if (items.Length == 0) continue;
                var kept = new List<object?>(items.Length);
                int before = unlinked.Count;
                foreach (var raw in items)
                {
                    Charge();
                    kept.Add(raw);
                    if (raw is not Reference r || objects.Dictionary(r) is not { Stream:null } note) continue;
                    bool link = objects.Name(note.Get("Subtype")) == "Link";
                    if (link && note.Get("Dest") is { } place ? Lost(doc.ResolveDestination(place)) : !SettleAction(r,"A") && link)
                    {
                        kept.RemoveAt(kept.Count-1);
                        unlinked.Add(objects.Final(r));
                    }
                    else SettleEvents(r);
                }
                if (unlinked.Count == before) continue;
                objects.Set(page,"Annots",kept.Count == 0 ? null : kept.ToArray());
            }
            if (unlinked.Count == 0) return;
            if (PdfFile.StructureEditor.Open(objects,catalog) is { } tags)
            {
                tags.RemoveAnnotations(unlinked);
                tags.Write();
            }
            foreach (var r in unlinked) objects.Erase(r);
        }

        // 12.3.3. A bookmark goes with the page it leads to. One that has others below it stays as their heading
        // and leads where the first of them does.
        void SettleBookmarks()
        {
            var outline = new PdfFile.OutlineEditor(objects,catalog,token);
            bool changed = false;
            // Bookmarks that have lost one below them.
            var emptied = new HashSet<PdfFile.OutlineEditor.Item>();
            foreach (var item in outline.Items.Reverse().ToArray())
            {
                Charge();
                bool lost;
                if (item.Values.Get("SE") is { } element && objects.Resolve(element) == null)
                {
                    outline.Set(item,"SE",null);
                    changed = true;
                }
                if (item.Values.Get("Dest") is { } place) lost = Lost(doc.ResolveDestination(place));
                else if (item.Values.Get("A") is { } action)
                {
                    var next = Settle(action);
                    lost = next == null;
                    if (!lost && !ReferenceEquals(next,action) && !Equals(next,action))
                    {
                        outline.Set(item,"A",next);
                        changed = true;
                    }
                }
                // A heading without a target of its own says nothing without the bookmarks below it.
                else lost = item.Kids.Count == 0 && emptied.Contains(item);
                if (!lost) continue;
                changed = true;
                if (item.Kids.Count == 0)
                {
                    emptied.Add(item.Parent!);
                    outline.Remove(item);
                    continue;
                }
                outline.Set(item,"Dest",item.Kids[0].Values.Get("Dest"));
                outline.Set(item,"A",item.Kids[0].Values.Get("A"));
                outline.Set(item,"SE",null);
            }
            if (changed) outline.Write();
        }

        void SettleNames()
        {
            // 12.3.2.4. Names for places, as a dictionary in the catalog or as a tree.
            var lost = doc.destinations.Where(p => Lost(doc.ResolveDestination(p.Value))).Select(p => p.Key).ToArray();
            if (lost.Any(k => k.Name))
            {
                var older = objects.Own(catalog,"Dests")!.Value;
                foreach (var (name,_) in lost.Where(k => k.Name)) objects.Set(older,name,null);
            }
            var directory = file.Dictionary(file.Catalog.Get("Names"));
            bool pages = directory?.Get("Pages") != null;
            if (lost.Any(k => !k.Name) || pages)
            {
                var names = objects.Own(catalog,"Names")!.Value;
                Filter(names,"Dests",lost.Where(k => !k.Name).Select(k => Encoding.Latin1.GetBytes(k.Key)));
                if (pages) Filter(names,"Pages",doc.Pairs(directory!.Get("Pages"),"Names").Where(p => p.Key is byte[] && file.Dictionary(p.Value) is { } page &&
                    doc.numbers.TryGetValue(page,out int n) && gone.Contains(n)).Select(p => (byte[])p.Key!));
            }
            SettleStart();

            void Filter(Reference owner,string key,IEnumerable<byte[]> gone)
            {
                var tree = PdfFile.LookupTree<byte[]>.Names(objects,owner,key);
                foreach (var name in gone.ToArray()) tree.Set(name,null);
                tree.Write();
            }
        }

        // 7.7.2. What happens when the document is opened, and on its events.
        void SettleStart()
        {
            if (file.Resolve(file.Catalog.Get("OpenAction")) is object?[] start)
            {
                if (Lost(doc.ResolveDestination(start))) objects.Set(catalog,"OpenAction",null);
            }
            else SettleAction(catalog,"OpenAction");
            SettleEvents(catalog);
        }

        // 12.4.3. The parts of an article on the pages. The others follow each other.
        void SettleArticles(HashSet<Reference> pages)
        {
            var threads = objects.Array(file.Catalog.Get("Threads"));
            if (threads.Length == 0) return;
            var kept = new List<object?>();
            foreach (var raw in threads)
            {
                kept.Add(raw);
                if (raw is not Reference thread || objects.Dictionary(thread)?.Get("F") is not Reference first) continue;
                var beads = new List<Reference>();
                var seen = new HashSet<Reference>();
                for (Reference? at = objects.Final(first); at is { } bead && objects.Dictionary(bead) is { Stream:null } d && seen.Add(bead);
                     at = d.Get("N") is Reference next ? objects.Final(next) : null)
                {
                    Charge();
                    beads.Add(bead);
                }
                var rest = beads.Where(b => objects.Dictionary(b)!.Get("P") is not Reference p || !pages.Contains(objects.Final(p))).ToArray();
                if (rest.Length == beads.Count) continue;
                foreach (var bead in beads.Except(rest)) objects.Erase(bead);
                if (rest.Length == 0)
                {
                    kept.RemoveAt(kept.Count-1);
                    objects.Erase(thread);
                    continue;
                }
                objects.Set(thread,"F",rest[0]);
                objects.Set(rest[0],"T",thread);
                for (int i = 0; i < rest.Length; i++)
                {
                    objects.Set(rest[i],"N",rest[(i+1)%rest.Length]);
                    objects.Set(rest[(i+1)%rest.Length],"V",rest[i]);
                }
            }
            if (kept.Count == threads.Length) return;
            // Before PDF 2.0 the list of the articles is an object of its own.
            objects.Set(catalog,"Threads",kept.Count == 0 ? null : objects.Add(kept.ToArray()));
        }
    }
}
