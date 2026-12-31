using FreeSlate.Html;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal sealed partial class StructureEditor
    {
        /// <summary>14.8.5.4.3. Tell elements where they are on their page after everything they have there has been moved.</summary>
        /// <param name="contents">The entries of the parent tree, and which marked content of them it is.</param>
        /// <param name="change">In the space of the page.</param>
        internal void Shift(IEnumerable<(int Key,int Content)> contents,Matrix change)
        {
            foreach (var group in contents.Distinct().Select(c => (Element:ElementOf(objects.Array(parents.Find(c.Key)).ElementAtOrDefault(c.Content)),c.Content)).Where(c => c.Element != null).GroupBy(c => c.Element!.Value))
            {
                Charge();
                var d = objects.Dictionary(group.Key)!;
                // An element that has more elsewhere keeps the box around all of it.
                if (Kids(group.Key).Length > group.Count()) continue;
                var raw = d.Get("A");
                if (objects.Resolve(raw) is object?[] list) objects.Set(group.Key,"A",list.Select(Placed).ToArray());
                else if (raw != null) objects.Set(group.Key,"A",Placed(raw));
            }

            object? Placed(object? raw)
            {
                if (objects.Dictionary(raw) is not { Stream:null } own || objects.Array(own.Get("BBox")) is not { Length:4 } box || box.Any(v => objects.Number(v) == null)) return raw;
                var corners = box.Select(v => objects.Number(v)!.Value).ToArray();
                var (x,y,r,t) = ContentTrace.Mapped(change,(corners[0],corners[1],corners[2],corners[3]));
                var next = ObjectPlan.Copy(own);
                next["BBox"] = new object?[] { x,y,r,t }.Select(v => (object?)Math.Round((double)v!,4)).ToArray();
                return next;
            }
        }

        /// <summary>14.7.4. Give new content of a page an element of its own, behind everything else that the page has.</summary>
        /// <param name="pages">The pages of the document in order.</param>
        /// <param name="page">The number of the page among them.</param>
        /// <param name="content">The number of the marked content.</param>
        internal void AddContent(IReadOnlyList<Reference> pages,int page,string role,int content,byte[]? alternative = null,Dict? attributes = null) =>
            AddContents(pages,page,role,[content],alternative,attributes);

        /// <summary>The same for several parts of the page, which are read one after the other.</summary>
        internal void AddContents(IReadOnlyList<Reference> pages,int page,string role,IReadOnlyList<int> contents,byte[]? alternative = null,Dict? attributes = null)
        {
            Charge(contents.Count);
            Gather();
            places = [];
            var (parent,at) = Behind(pages,page);
            places = null;
            var added = new List<(int Content,Reference Element)>();
            foreach (int content in contents)
            {
                var element = new Dict { ["Type"] = "StructElem",["S"] = role,["P"] = parent,["Pg"] = pages[page],["K"] = (double)content };
                if (alternative != null) element["Alt"] = alternative;
                if (attributes != null) element["A"] = attributes;
                added.Add((content,objects.Add(element)));
                Adopt(added[^1].Element,parent);
            }
            Insert(parent,at,[.. added.Select(a => a.Element)]);
            Enter(pages[page],added);
        }

        /// <summary>14.9.3. Say what a picture shows, for those who cannot see it.</summary>
        /// <param name="description">Null takes it away.</param>
        /// <returns>Whether the content belongs to an element that can say it.</returns>
        internal bool Describe(int key,int content,byte[]? description)
        {
            var element = ElementOf(objects.Array(parents.Find(key)).ElementAtOrDefault(content));
            for (int i = 0; i < 64 && element is { } at && at != root; i++)
            {
                var d = objects.Dictionary(at)!;
                if (Role(d) is "Figure" or "Formula")
                {
                    if (description != null || d.ContainsKey("Alt")) objects.Set(at,"Alt",description);
                    return true;
                }
                element = d.Get("P") is Reference above && objects.Dictionary(above) is { Stream:null } ? objects.Final(above) : null;
            }
            return false;
        }
    }
}
