using System.Globalization;
using System.Text;
using FreeSlate.Rendering;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

/// <summary>An area of an exported page that leads somewhere, in points from the page's top left.</summary>
readonly record struct PageLink(TextLink Link, double X, double Y, double Width, double Height)
{
    /// <summary>The part of the document it stands in.</summary>
    internal TagKey? Key { get; init; }
    /// <summary>The text that leads there.</summary>
    internal string? Says { get; init; }
}

/// <summary>What the items of an exported page have to do with links, where the page shows it, in points from its top left.</summary>
sealed class PageLeads
{
    internal List<PageLink> Links { get; } = [];
    /// <summary>The places in shapes. Those of the page itself are its scene's.</summary>
    internal List<BookmarkItem> Places { get; } = [];
    /// <summary>The areas of drawings, by their owners.</summary>
    internal Dictionary<object,(double X,double Y,double Width,double Height)> Areas { get; } = [];

    readonly Stack<TagKey> open = new();
    /// <summary>The part of the document that the items which follow belong to.</summary>
    internal TagKey? Key => open.TryPeek(out var key) ? key : null;

    internal void Meet(TagItem item,(double X,double Y,double Width,double Height)? area)
    {
        if (item.Key == null) { open.TryPop(out _); return; }
        // A link without an owner is one of its own within what stands around it.
        open.Push(item.Key is { Owner:null, Link:{ } own } ? new(Key?.Owner,item.Key.Part,own) : item.Key);
        if (area is not { } box || item.Key.Owner is not { } owner) return;
        if (Areas.TryGetValue(owner,out var known))
        {
            double x = Math.Min(box.X,known.X), y = Math.Min(box.Y,known.Y);
            box = (x,y,Math.Max(box.X+box.Width,known.X+known.Width)-x,Math.Max(box.Y+box.Height,known.Y+known.Height)-y);
        }
        Areas[owner] = box;
    }
}

sealed partial class PdfFile
{
    // More links or bookmarks than this do not help any reader, and they
    // must not keep the pages themselves from being written.
    const int MostLinks = 500_000, MostBookmarks = 100_000;

    // Adds to a new file of the graphics backend what the pages have beside
    // their drawing: links (12.5.6.5), an outline (12.3.3) and with tags the
    // structure of the document (14.7). The objects of the backend are copied
    // as they are, except the pages, their programs and the catalog. Nothing is
    // written, and false returned, for a document of too many parts for tags.
    internal static bool WriteNavigation(byte[] bytes,IReadOnlyList<PageScene> pages,IReadOnlyList<PageLeads> leads,
        bool bookmarks,Stream output,PageTags? tags = null,CancellationToken token = default)
    {
        var file = new PdfFile(bytes,null,null);
        int last = bytes.AsSpan().LastIndexOf("startxref"u8), end = file.lastTableTrailer;
        if (file.visited.Count != 1 || file.Warnings.Count != 0 || end < 0 || last < 0 ||
            file.trailer.Get("Root") is not Reference root || file.trailer.Get("Encrypt") != null)
            throw new InvalidDataException("Unexpected PDF export cross-reference format.");
        int xref = new Lexer(bytes,last+9).Integer();
        var nodes = new List<Dict>();
        file.WalkPageTree(file.Catalog.Get("Pages"),0,(_,node,_,kids,_) => { if (kids == null) nodes.Add(node); return 0; });
        if (nodes.Count != pages.Count || leads.Count != pages.Count) throw new InvalidDataException("Export page count mismatch.");

        var added = new ObjectPlan((int)file.Num(file.trailer.Get("Size")),whole:true);
        var changed = new Dictionary<int,Dict>();
        var places = new PagePlaces(pages,leads);
        var frames = nodes.ConvertAll(n => file.Numbers(n.Get("MediaBox")) is [var left,_,_,var top]
            ? (Left:left,Top:top,Unit:file.Num(n.Get("UserUnit"),1)) : throw new InvalidDataException("Unexpected PDF export bounds."));
        // 12.3.2.2. Keep the magnification the reader has chosen.
        object?[] Destination((int Page,double X,double Y) at)
        {
            var (left,top,unit) = frames[at.Page];
            return [file.ReferenceTo(nodes[at.Page]),"XYZ",Hundredths(left+Math.Max(0,at.X-3)/unit),Hundredths(top-at.Y/unit),null];
        }

        PageStructure? structure = null;
        try { if (tags != null) structure = new(file,nodes,pages,leads,tags,added,changed,token); }
        catch (TooManyPartsException) { return false; }
        int count = 0;
        for (int i = 0; i < nodes.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var (left,top,unit) = frames[i];
            var notes = new List<object?>(file.Array(nodes[i].Get("Annots")));
            int before = notes.Count;
            foreach (var area in Joined(leads[i].Links))
            {
                if (count >= MostLinks) break;
                var note = new Dict
                {
                    ["Type"] = "Annot", ["Subtype"] = "Link", ["F"] = 4,
                    ["Rect"] = new object[] { Hundredths(left+area.X/unit),Hundredths(top-(area.Y+area.Height)/unit),
                        Hundredths(left+(area.X+area.Width)/unit),Hundredths(top-area.Y/unit) },
                    ["Border"] = new object[] { 0,0,0 }
                };
                if (places.Find(area.Link,i) is { } place) note["Dest"] = Destination(place);
                else if (area.Link.Href is { } href && !href.StartsWith('#') && LinkAddress(href) is { } address)
                    note["A"] = new Dict { ["Type"] = "Action", ["S"] = "URI", ["URI"] = Encoding.ASCII.GetBytes(address) };
                else continue;
                if (area.Link.Tooltip is { Length:>0 } tip) note["Contents"] = TextBytes(Short(tip));
                var reference = added.Add(note);
                structure?.Link(i,area,note,reference);
                notes.Add(reference);
                count++;
            }
            if (notes.Count == before) continue;
            var page = ObjectPlan.Copy(nodes[i]);
            page["Annots"] = notes.ToArray();
            // 14.8.2.4. From link to link in the order of the text, not of the page.
            if (structure != null) page["Tabs"] = "S";
            changed.Add(file.ReferenceTo(nodes[i]).Id,page);
        }
        var catalog = ObjectPlan.Copy(file.Catalog);
        if (bookmarks && Outline(pages,added,Destination) is { } outline) catalog["Outlines"] = outline;
        structure?.Write(catalog);
        if (structure != null || catalog.ContainsKey("Outlines")) changed.Add(root.Id,catalog);
        Splice(file,xref,added,changed,output,structure != null,token);
        return true;
    }

    static double Hundredths(double value) => Math.Round(value,2);

    // A text of the document in one line, without what a text string cannot hold.
    static byte[] Words(string text) => TextBytes(Short(string.Join(' ',text.Split(Blanks,StringSplitOptions.RemoveEmptyEntries))));
    static readonly char[] Blanks = [.. Enumerable.Range(0,33).Select(c => (char)c)];

    static string Short(string text)
    {
        const int most = 2000;
        if (text.Length <= most) return text;
        return text[..(char.IsHighSurrogate(text[most-1]) ? most-1 : most)]+"…";
    }

    // The runs of one link in a line of text are one area, in the order they
    // are drawn. What is drawn twice, as text with a shadow, is one as well.
    static IEnumerable<PageLink> Joined(IReadOnlyList<PageLink> links)
    {
        var known = new HashSet<PageLink>();
        PageLink? open = null;
        foreach (var next in links)
        {
            if (!known.Add(next)) continue;
            if (open is { } last)
            {
                double gap = next.X-(last.X+last.Width), low = Math.Max(last.Y+last.Height,next.Y+next.Height), high = Math.Min(last.Y,next.Y);
                if (last.Link == next.Link && last.Key == next.Key && Math.Abs(gap) <= 1 && low-high < 1.5*Math.Max(last.Height,next.Height) &&
                    Math.Min(last.Y+last.Height,next.Y+next.Height)-Math.Max(last.Y,next.Y) > 0.5*Math.Min(last.Height,next.Height))
                {
                    open = last with { Y = high, Width = next.X+next.Width-last.X, Height = low-high, Says = last.Says+next.Says };
                    continue;
                }
                yield return last;
            }
            open = next;
        }
        if (open is { } rest) yield return rest;
    }

    // Where the links within a document lead on its pages.
    sealed class PagePlaces
    {
        readonly Dictionary<string,(int Page,double X,double Y)> named = new(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<int,int> slides = [];
        readonly int count;

        internal PagePlaces(IReadOnlyList<PageScene> pages,IReadOnlyList<PageLeads> leads)
        {
            count = pages.Count;
            for (int i = 0; i < pages.Count; i++)
            {
                slides.TryAdd(pages[i].Number,i);
                foreach (var place in pages[i].Places.Concat(leads[i].Places)) named.TryAdd(place.Name,(i,place.X,place.Y));
            }
            for (int i = 0; i < pages.Count; i++)
                foreach (var place in pages[i].Items.OfType<BookmarkItem>()) named.TryAdd(place.Name,(i,place.X,place.Y));
            // The top of a text, which Word knows without a bookmark.
            named.TryAdd("_top",default);
        }

        internal (int Page,double X,double Y)? Find(TextLink link,int from)
        {
            int? page = link.Action switch
            {
                "first" => 0, "last" => count-1, "next" => from+1, "previous" => from-1,
                _ => null
            };
            if (page is { } step) return step >= 0 && step < count ? (step,0,0) : null;
            if (link.Href is not ['#',.. var name]) return null;
            if (named.TryGetValue(name,out var place)) return place;
            return name.StartsWith("slide-",StringComparison.Ordinal) && int.TryParse(name.AsSpan(6),NumberStyles.None,CultureInfo.InvariantCulture,out int number) &&
                slides.TryGetValue(number,out int at) ? (at,0,0) : null;
        }
    }

    sealed class Bookmark(int level,Reference id,Dict item)
    {
        internal readonly int Level = level;
        internal readonly Reference Id = id;
        internal readonly Dict Item = item;
        internal readonly List<Bookmark> Kids = [];
    }

    // 12.3.3. The first level is visible. A reader opens the others, as in
    // the files Word writes.
    static Reference? Outline(IReadOnlyList<PageScene> pages,ObjectPlan plan,Func<(int,double,double),object?[]> destination)
    {
        if (pages.All(p => p.Outline.Count == 0)) return null;
        var top = new Dict { ["Type"] = "Outlines" };
        var all = new List<Bookmark> { new(0,plan.Add(top),top) };
        var path = new Stack<Bookmark>(all);
        for (int i = 0; i < pages.Count; i++)
            foreach (var entry in pages[i].Outline)
            {
                if (all.Count > MostBookmarks) break;
                int level = Math.Max(1,entry.Level);
                while (path.Peek().Level >= level) path.Pop();
                var parent = path.Peek();
                var item = new Dict { ["Title"] = TextBytes(Short(entry.Title)), ["Parent"] = parent.Id };
                var next = new Bookmark(level,plan.Add(item),item);
                if (parent.Kids is [..,var before]) (item["Prev"],before.Item["Next"]) = (before.Id,next.Id);
                item["Dest"] = destination((i,entry.X,entry.Y));
                parent.Kids.Add(next);
                path.Push(next);
                all.Add(next);
            }
        foreach (var owner in all)
            if (owner.Kids.Count > 0)
            {
                (owner.Item["First"],owner.Item["Last"]) = (owner.Kids[0].Id,owner.Kids[^1].Id);
                // Table 150. The outline as a whole counts only what stands below open entries.
                if (owner != all[0]) owner.Item["Count"] = -owner.Kids.Count;
            }
        return all[0].Id;
    }

    // 12.6.4.8. An address consists of ASCII characters (RFC 3986). Others
    // are written by their bytes in UTF-8, which Word leaves as they are, and
    // a path as the address of a file. An address that runs a script is none.
    internal static string? LinkAddress(string target)
    {
        target = target.Trim();
        if (target is [var drive,':','\\' or '/',..] && char.IsAsciiLetter(drive)) target = "file:///"+target;
        else if (target.StartsWith(@"\\",StringComparison.Ordinal)) target = "file:"+target;
        int colon = target.IndexOf(':');
        string scheme = colon > 0 && target.AsSpan(0,colon).IndexOfAnyExcept(Scheme) < 0 ? target[..colon].ToLowerInvariant() : "";
        if (scheme is "javascript" or "vbscript" or "data") return null;
        if (scheme is "" or "file") target = target.Replace('\\','/');
        // The code of a field has its backslashes doubled.
        if (scheme == "file" && target.AsSpan(colon+1).StartsWith("//"))
            target = string.Concat(target.Where((c,i) => i <= colon+3 || c != '/' || target[i-1] != '/'));
        else if (target.AsSpan(colon+1).StartsWith("//"))
        {
            int from = colon+3, to = target.AsSpan(from).IndexOfAny("/?#") is >= 0 and var part ? from+part : target.Length;
            from += target.AsSpan(from,to-from).LastIndexOf('@')+1;
            if (target.AsSpan(from,to-from).IndexOf(':') is >= 0 and var port) to = from+port;
            if (target.AsSpan(from,to-from).ContainsAnyExceptInRange('\0','\x7f'))
                try { target = target[..from]+new IdnMapping().GetAscii(target,from,to-from)+target[to..]; }
                catch (ArgumentException) { }
            // RFC 3986, 6.2.3, and Office's own files: no path is the root.
            int path = target.AsSpan(colon+3).IndexOfAny("/?#") is >= 0 and var end ? colon+3+end : target.Length;
            if (scheme is "http" or "https" && path > colon+3 && (path == target.Length || target[path] != '/')) target = target.Insert(path,"/");
        }
        var bytes = Encoding.UTF8.GetBytes(target);
        var result = new StringBuilder();
        for (int i = 0; i < bytes.Length; i++)
        {
            byte b = bytes[i];
            if (b is <= 0x20 or >= 0x7f || "\"<>\\^`{|}".Contains((char)b) ||
                b == '%' && !(i+2 < bytes.Length && char.IsAsciiHexDigit((char)bytes[i+1]) && char.IsAsciiHexDigit((char)bytes[i+2])))
                result.Append('%').Append(b.ToString("X2",CultureInfo.InvariantCulture));
            else result.Append((char)b);
        }
        // Annex C: the longest string every reader has to accept.
        return result.Length is 0 or > 32767 ? null : result.ToString();
    }

    static readonly System.Buffers.SearchValues<char> Scheme =
        System.Buffers.SearchValues.Create("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+-.");

    // 7.5. The body of the backend's file with some objects replaced and
    // others behind them, a new table and the trailer it had. Packed, the new
    // ones share streams and the table is one (7.5.7 and 7.5.8, version 1.5).
    static void Splice(PdfFile file,int xref,ObjectPlan added,Dictionary<int,Dict> changed,Stream output,bool packed,CancellationToken token)
    {
        var bytes = file.data;
        var entries = file.index.Where(p => p.Value.Offset >= 0).OrderBy(p => p.Value.Offset).ToArray();
        var streams = packed ? new ObjectStreamWriter(added,token,compact:true) : null;
        var offsets = new long[added.Size];
        long written = 0;
        using var part = new MemoryStream();
        void Write(ReadOnlySpan<byte> data)
        {
            output.Write(data);
            written += data.Length;
        }
        void Ascii(FormattableString text) => Write(Encoding.ASCII.GetBytes(text.ToString(CultureInfo.InvariantCulture)));
        void Finish(Action<MemoryStream> write)
        {
            part.SetLength(0);
            write(part);
            Write(part.GetBuffer().AsSpan(0,(int)part.Length));
        }
        void Object(int id,object? value)
        {
            token.ThrowIfCancellationRequested();
            offsets[id] = written;
            Ascii($"{id} 0 obj\n");
            Finish(o => ObjectPlan.WriteObject(o,value,whole:true));
        }
        if (entries.Length == 0) throw new InvalidDataException("Empty PDF export.");
        var header = bytes[..entries[0].Value.Offset];
        if (packed && header.AsSpan().StartsWith("%PDF-1."u8) && header[7] < '7') header[7] = (byte)'7';
        Write(header);
        for (int i = 0; i < entries.Length; i++)
        {
            var (id,address) = entries[i];
            int end = i+1 < entries.Length ? entries[i+1].Value.Offset : xref;
            if (address.Container != 0 || address.Generation != 0 || id <= 0 || id >= added.First || address.Offset >= end)
                throw new InvalidDataException("Unexpected export object address.");
            if (changed.TryGetValue(id,out var value)) { Object(id,value); continue; }
            offsets[id] = written;
            Write(bytes.AsSpan(address.Offset,end-address.Offset));
        }
        for (int i = 0; i < added.Added.Count; i++)
            if (streams?.Locations.ContainsKey(added.First+i) != true) Object(added.First+i,added.Added[i]);
        long table = written, free = 0;
        if (streams != null)
        {
            // The table is the last object and names itself.
            int size = offsets.Length+1;
            var rows = new byte[checked(7*size)];
            for (int id = 0; id < offsets.Length; id++)
            {
                var row = rows.AsSpan(7*id,7);
                if (streams.Locations.TryGetValue(id,out var slot)) ObjectStreamWriter.Record(row,2,slot.Container,slot.Slot);
                else if (offsets[id] > 0) ObjectStreamWriter.Record(row,1,checked((int)offsets[id]),0);
                else ObjectStreamWriter.Record(row,0,0,id == 0 ? 65535 : 0);
            }
            ObjectStreamWriter.Record(rows.AsSpan(7*(size-1),7),1,checked((int)table),0);
            var index = ObjectPlan.Copy(file.trailer,"Prev","XRefStm");
            (index["Type"],index["Size"],index["W"],index["Filter"]) = ("XRef",size,new object[] { 1,4,2 },"FlateDecode");
            index.Stream = FilterWriter.Encode(rows,[new("FlateDecode")],token);
            Ascii($"{size-1} 0 obj\n");
            Finish(o => ObjectPlan.WriteObject(o,index,whole:true));
            Ascii($"startxref\n{table}\n%%EOF\n");
            return;
        }
        for (int id = offsets.Length-1; id >= 0; id--)
            if (offsets[id] == 0) (offsets[id],free) = (-free,id);
        Ascii($"xref\n0 {offsets.Length}\n");
        for (int id = 0; id < offsets.Length; id++)
            if (offsets[id] > 0) Ascii($"{offsets[id]:D10} 00000 n \n");
            else Ascii($"{-offsets[id]:D10} {(id == 0 ? 65535 : 0):D5} f \n");
        var trailer = ObjectPlan.Copy(file.trailer);
        trailer["Size"] = offsets.Length;
        Ascii($"trailer\n");
        Finish(o => new ValueWriter(o,whole:true).Write(trailer));
        Ascii($"\nstartxref\n{table}\n%%EOF\n");
    }
}
