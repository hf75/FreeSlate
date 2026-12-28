using System.Globalization;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // What a document says about its pages in other places: names, bookmarks, attached files.
    sealed partial class PageImport
    {
        void TakeNames()
        {
            // 12.3.2.4. Other files can lead to a page by a name. One that is taken goes on meaning the same as before.
            var places = source.destinations.Select(p => (Name:Encoding.Latin1.GetBytes(p.Key.Key),Place:Destination(p.Value))).Where(p => p.Place != null).ToArray();
            if (places.Length != 0)
            {
                var names = Tree("Dests");
                foreach (var (name,place) in places)
                    if (names.Find(name) == null && !target.destinations.ContainsKey((Encoding.Latin1.GetString(name),true))) names.Set(name,place);
                names.Write();
            }
            var directory = origin.Dictionary(from.Catalog.Get("Names"));
            // 12.6.4.17. The functions that the scripts of fields and links call.
            if (scripts && options.Scripts && directory?.Get("JavaScript") is { } all)
            {
                var names = Tree("JavaScript");
                foreach (var (key,raw) in source.Pairs(all,"Names",rawValues:true))
                    if (key is byte[] name && !names.Pairs.Any(p => Alike(raw,p.Value))) names.Set(Free(names,name),Action(raw,0));
                names.Write();
            }
            if (!Whole || !options.Attachments) return;
            if (directory?.Get("EmbeddedFiles") is { } files)
            {
                var names = Tree("EmbeddedFiles");
                foreach (var (key,raw) in source.Pairs(files,"Names",rawValues:true))
                    if (key is byte[] name && Convert(raw) is { } file) names.Set(Free(names,name),file);
                names.Write();
            }
            // 14.13.2. The files that belong to the document as a whole.
            var associated = origin.Array(from.Catalog.Get("AF")).Select(Convert).Where(f => f != null).ToArray();
            if (associated.Length != 0) objects.Set(catalog,"AF",objects.Array(objects.Dictionary(catalog)!.Get("AF")).Concat(associated).ToArray());

            PdfFile.LookupTree<byte[]> Tree(string key) => PdfFile.LookupTree<byte[]>.Names(objects,objects.Own(catalog,"Names",create:true)!.Value,key);
        }

        static byte[] Free(PdfFile.LookupTree<byte[]> names,byte[] name)
        {
            var own = name;
            // In UTF-16 every character has two bytes.
            var code = name is [0xFE,0xFF,..] ? Encoding.BigEndianUnicode : Encoding.ASCII;
            for (int i = 2; names.Find(own) != null; i++) own = [..name,..code.GetBytes("_"+i.ToString(CultureInfo.InvariantCulture))];
            return own;
        }

        // 12.3.3. Bookmarks that lead to the pages, with the ones above them as headings.
        void TakeBookmarks(IReadOnlyList<Reference> pages,int at)
        {
            var found = new List<PdfFile.OutlineEditor.Item>();
            if (options.Bookmarks) found.AddRange(Bookmarks());
            if (options.Heading is { Length:>0 } heading)
            {
                var top = new PdfFile.OutlineEditor.Item();
                top.Values["Title"] = PdfFile.TextBytes(heading);
                top.Values["Dest"] = new object?[] { taken[numbers[0]],"Fit" };
                foreach (var item in found)
                {
                    item.Parent = top;
                    top.Kids.Add(item);
                }
                found = [top];
            }
            if (found.Count == 0) return;
            var outline = new PdfFile.OutlineEditor(objects,catalog,token);
            var places = pages.Select((p,i) => (p,i)).ToDictionary(p => p.p,p => p.i);
            // Before the first one at the top that leads to a page behind them.
            int before = outline.Root.Kids.FindIndex(k => Page(k) >= at);
            if (before < 0) before = outline.Root.Kids.Count;
            foreach (var item in found) outline.Insert(outline.Root,before++,item);
            outline.Write();

            int? Page(PdfFile.OutlineEditor.Item item)
            {
                var raw = item.Values.Get("Dest") ?? (objects.Dictionary(item.Values.Get("A")) is { } action && objects.Name(action.Get("S")) == "GoTo" ? action.Get("D") : null);
                if (raw == null) return null;
                if (objects.Resolve(raw) is object?[] { Length:>0 } items) return items[0] is Reference r && places.TryGetValue(objects.Final(r),out int own) ? own : null;
                return target.ResolveDestination(raw) is { } place ? place.Page-1 : null;
            }
        }

        List<PdfFile.OutlineEditor.Item> Bookmarks()
        {
            var outline = new PdfFile.OutlineEditor(origin,sourceCatalog,token);
            var made = new Dictionary<PdfFile.OutlineEditor.Item,PdfFile.OutlineEditor.Item>();
            foreach (var item in outline.Items.Reverse())
            {
                Charge();
                object? place = item.Values.Get("Dest") is { } raw ? Destination(raw) : null;
                var action = item.Values.Get("A") is { } own && place == null ? Action(own,0) : null;
                // What does not lead to a page belongs to the document as a whole.
                bool here = place != null || action != null && (Whole || Leads(item.Values.Get("A"))) || Whole && item.Values.Get("Dest") == null;
                var kids = item.Kids.Where(made.ContainsKey).Select(k => made[k]).ToArray();
                if (!here && kids.Length == 0) continue;
                var copy = new PdfFile.OutlineEditor.Item { Open = item.Open };
                foreach (var (key,value) in item.Values)
                    if (key is not ("Dest" or "A" or "AA") && Convert(value) is { } kept) copy.Values[key] = kept;
                if (!here)
                {
                    // The heading leads where the first one below it does.
                    (place,action) = (kids[0].Values.Get("Dest"),kids[0].Values.Get("A"));
                    copy.Values.Remove("SE");
                }
                if (place != null) copy.Values["Dest"] = place;
                if (action != null) copy.Values["A"] = action;
                foreach (var kid in kids)
                {
                    kid.Parent = copy;
                    copy.Kids.Add(kid);
                }
                made.Add(item,copy);
            }
            return outline.Root.Kids.Where(made.ContainsKey).Select(k => made[k]).ToList();

            bool Leads(object? raw) => origin.Dictionary(raw) is { Stream:null } d && origin.Name(d.Get("S")) == "GoTo" && Destination(d.Get("D")) != null;
        }

        // What a new document takes over from the only one its pages come from.
        void TakeDocument()
        {
            foreach (string key in new[] { "Lang","PageLayout","PageMode","OutputIntents","URI","MarkInfo","Metadata","ViewerPreferences" })
                if (Convert(key == "ViewerPreferences" && origin.Dictionary(from.Catalog.Get(key)) is { Stream:null } preferences ?
                    ObjectPlan.Copy(preferences,"PrintPageRange") : from.Catalog.Get(key)) is { } value) objects.Set(catalog,key,value);
            if (tags == null) objects.Set(catalog,"MarkInfo",null);
            if (objects.Dictionary(catalog)!.Get("Outlines") == null && objects.Name(objects.Dictionary(catalog)!.Get("PageMode")) == "UseOutlines") objects.Set(catalog,"PageMode",null);
            var start = from.Catalog.Get("OpenAction");
            var opening = origin.Resolve(start) is object?[] ? Destination(start) : start != null ? Action(start,0) : null;
            if (opening != null) objects.Set(catalog,"OpenAction",opening);
            if (from.Info is { Stream:null } info && Convert(ObjectPlan.Copy(info)) is Dict { Count:>0 } properties) objects.Plan.NewInfo = objects.Add(properties);
        }
    }
}
