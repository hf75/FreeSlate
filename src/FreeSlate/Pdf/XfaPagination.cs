using System.Xml.Linq;
using static FreeSlate.Pdf.Xfa;

namespace FreeSlate.Pdf;

sealed partial class XfaLayout
{
    // XFA 3.3 chapter 8. Search qualified page areas in document order.
    // The logical first page and the physical front/back state are distinct.
    string strategy = "";
    bool Qualified => strategy is "duplexPaginated" or "simplexPaginated";
    bool Duplex => strategy == "duplexPaginated";
    int finalPage,finalMaster;
    bool overfilled;

    int? QualifiedMaster(int number,bool blank,string? ending = null)
    {
        bool even = Duplex && number%2 == 0;
        for (int i = 0; i < masters.Length; i++)
        {
            if ((remaining -= 8) < 0) throw Limit();
            var master = masters[i];
            string side = Attr(master,"oddOrEven");
            string usage = Attr(master,"blankOrNotBlank");
            string position = Attr(master,"pagePosition");
            if (even && side == "odd" || !even && side == "even") continue;
            if (blank && usage == "notBlank" || !blank && usage == "blank") continue;
            if (ending != null ? position != ending :
                position is not ("" or "any") && position != (number == 1 ? "first" : "rest")) continue;
            return i;
        }
        return null;
    }

    List<XfaSheet> Finish()
    {
        if (!Qualified || finalPage != 0) return pages;
        int n = pages.Count;
        bool replaced = false;
        foreach (var ending in n == 1 ? new[] { "only","last" } : ["last"])
        {
            if (QualifiedMaster(n,false,ending) is not { } last) continue;
            string current = Attr(masters[currentMaster],"pagePosition");
            if (regions[last].Length == regions[currentMaster].Length && (ending == "only" || current is not ("first" or "last")))
            {
                // Relayout is bounded to one probe per terminal candidate.
                // Earlier sheets use the same masters, data and flow rules.
                var candidate = new XfaLayout(merge,defaultWidth,defaultHeight,metrics,lookup)
                {
                    finalPage = n,finalMaster = last
                };
                var revised = candidate.Pages();
                if (revised.Count == n && !candidate.overfilled && candidate.currentMaster == last)
                {
                    pages[^1] = revised[^1];
                    SkippedImages |= candidate.SkippedImages;
                    replaced = true;
                    break;
                }
            }
        }
        if (!replaced && QualifiedMaster(n+1,true,"last") is { } terminal)
            NewPage(terminal,blank:true);
        if (Duplex && pages.Count%2 != 0) NewPage(blank:true);
        return pages;
    }
}
