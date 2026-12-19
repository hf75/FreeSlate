using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed partial class XfaMerge
{
    Dictionary<XObject,int>? ranks;
    void IndexGroups()
    {
        if (ranks != null) return;
        ranks = [];
        if (Data == null) return;
        var pending = new Queue<XElement>();
        pending.Enqueue(Data);
        while (pending.TryDequeue(out var entry))
        {
            som.Charge(1);
            ranks[entry] = ranks.Count;
            foreach (var child in entry.Elements()) pending.Enqueue(child);
        }
    }

    // XFA 3.3 chapter 9. Qualify alternatives without consuming matches.
    // Even when two options match, a choice contributes only one member.
    IEnumerable<XElement> OrderedItems(XfaInstance parent,XElement? scope)
    {
        var items = parent.Source.Elements().Where(Item);
        string order = Attr(parent.Source,"relation");
        if (parent.Source.Name.LocalName != "subformSet" || order is not ("choice" or "unordered")) return items;
        if (record == null || Data?.HasElements != true)
            return order == "choice" ? items.Take(1) : items;
        IndexGroups();
        int Rank(XElement item)
        {
            som.Charge(1);
            var bind = Child(item,"bind");
            string key = Attr(item,"name");
            string reference = Attr(bind,"ref");
            if (Attr(bind,"match") == "none") return int.MaxValue;
            if (item.Name.LocalName == "subformSet")
                return item.Elements().Where(Item).Select(Rank).DefaultIfEmpty(int.MaxValue).Min();
            IReadOnlyList<XObject> matches = reference != "" ? som.Select(scope,reference,parent.Index).Matches :
                Attr(bind,"match") == "global" ? som.Global(scope,key,true).Matches : som.Named(scope,key,false);
            int rank = int.MaxValue;
            foreach (var node in matches)
            {
                som.Charge(1);
                if (!consume || !used.Contains(node))
                    rank = Math.Min(rank,ranks!.GetValueOrDefault(node,int.MaxValue));
            }
            return rank;
        }
        var sorted = items.Select(item => (Item:item,Priority:Rank(item))).OrderBy(x => x.Priority);
        return (order == "choice" ? sorted.Where(x => x.Priority != int.MaxValue).Take(1) : sorted)
            .Select(x => x.Item).ToArray();
    }
}
