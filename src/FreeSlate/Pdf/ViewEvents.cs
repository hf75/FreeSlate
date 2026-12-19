using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfViewEvent(string Trigger, int Page, int? AnnotationIndex, PdfActionResult Action);

/// <summary>Effects in PDF event order. Destination is the last local navigation
/// request. Applying it is a separate host decision, avoiding automatic jump loops.</summary>
public sealed record PdfViewUpdate(int CurrentPage, IReadOnlyList<int> VisiblePages, IReadOnlyList<PdfViewEvent> Events)
{
    public PdfDestination? Destination => Events.LastOrDefault(e => e.Action.Destination != null)?.Action.Destination;
    public bool Redraw => Events.Any(e => e.Action.Applied.Any(a => a is "Hide" or "SetOCGState" or "ResetForm"));
}

public sealed partial class PdfDocument
{
    /// <summary>Explicit session for catalog, page and annotation triggers.
    /// Opening a file for inspection does not start a session.</summary>
    public ViewEvents CreateViewEvents(IPdfActionHost? host = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        return new(this,host);
    }

    public sealed class ViewEvents
    {
        readonly PdfDocument doc;
        readonly IPdfActionHost? host;
        int current;
        SortedSet<int> visible = [];
        bool busy, started, closed;

        internal ViewEvents(PdfDocument document, IPdfActionHost? handler) => (doc, host) = (document,handler);

        /// <summary>Update the open page and the set of geometrically visible pages.
        /// Pass zero on first entry to use a local OpenAction destination.</summary>
        public PdfViewUpdate Show(int page = 0, IEnumerable<int>? visiblePages = null, bool openAction = true)
        {
            if (page == 0 && started) throw new ArgumentOutOfRangeException(nameof(page));
            if (page != 0) _ = doc.Page(page);
            var next = new SortedSet<int>();
            int remaining = 1_000_000;
            if (visiblePages != null)
                foreach (int p in visiblePages)
                {
                    if (--remaining < 0) throw new InvalidDataException("PDF visible page limit.");
                    _ = doc.Page(p);
                    next.Add(p);
                }
            return Change(page,next,visiblePages == null,openAction,false);
        }

        public PdfViewUpdate Close() => Change(0,[],false,false,true);

        PdfViewUpdate Change(int page, SortedSet<int> next, bool useCurrent, bool openAction, bool closing)
        {
            ObjectDisposedException.ThrowIf(doc.disposed || closed,this);
            if (busy || doc.inActionCallback) throw new InvalidOperationException("Reentrant PDF page event.");
            if (!closing) doc.RequirePresentation();
            var log = new List<PdfViewEvent>();
            int visits = 2_000_000;
            var file = doc.file;
            void Event(string key,int p,Dict owner,int? index = null,bool catalog = false)
            {
                if (file.Resolve(key=="OpenAction" ? owner.Get(key) : file.Dictionary(owner.Get("AA"))?.Get(key))==null) return;
                if (log.Count >= 8192) throw new InvalidDataException("PDF page event count limit.");
                var route = host == null ? null : new ActionRoute(host,key,index);
                var result = catalog ? doc.DispatchCatalog(key,p,route) : doc.DispatchOwner(p,index,key,route);
                log.Add(new(key,p,index,result));
            }
            void Annotations(int p, string key)
            {
                // Flag visibility and OCG membership do not suppress PO/PC/PV/PI.
                var items = file.Array(doc.Page(p).Page.Get("Annots"));
                if ((visits -= items.Length+1) < 0) throw new InvalidDataException("PDF page event scan limit.");
                for (int i = 0; i < items.Length; i++)
                    if (file.Dictionary(items[i]) is { } item) Event(key,p,item,i);
            }

            busy = true;
            try
            {
                if (!started && !closing)
                {
                    if (openAction && host != null && doc.AccessRights.CanCopy)
                    {
                        int initial = page == 0 ? 1 : page;
                        foreach (var (_,raw) in file.NamedEntries("JavaScript",1024))
                        {
                            if (file.Dictionary(raw) is not { Stream:null } script || file.Name(script.Get("S")) != "JavaScript") continue;
                            if (doc.SuppressRequirementHandler(script)) continue;
                            var result = doc.RunLocalActions(script,initial,route:new(host,"JavaScript",null));
                            log.Add(new("JavaScript",initial,null,result));
                        }
                    }
                    if (openAction) Event("OpenAction",page == 0 ? 1 : page,file.Catalog,catalog:true);
                    if (page == 0) page = log.LastOrDefault()?.Action.Destination?.Page ?? 1;
                    _ = doc.Page(page);
                }
                if (useCurrent) next.Add(page);
                foreach (int p in visible)
                    if (!next.Contains(p)) Annotations(p,"PI");
                if (current != page && current > 0)
                {
                    Annotations(current,"PC");
                    Event("C",current,doc.Page(current).Page);
                }
                if (closing)
                {
                    if (started) Event("WC",current,file.Catalog,catalog:true);
                    closed = true;
                }
                else
                {
                    if (current != page)
                    {
                        Event("O",page,doc.Page(page).Page);
                        Annotations(page,"PO");
                    }
                    foreach (int p in next)
                        if (!visible.Contains(p)) Annotations(p,"PV");
                }
                (started,current,visible) = (true,page,next);
                return new(current,next.ToArray(),log);
            }
            finally { busy = false; }
        }
    }

    internal bool HasPageTriggers()
    {
        foreach (var page in pages)
        {
            if (page.Page.Get("AA") != null) return true;
            foreach (var raw in file.Array(page.Page.Get("Annots")))
                if (file.Dictionary(raw) is { } d && file.Dictionary(d.Get("AA")) is { } aa &&
                    (aa.Get("PO") != null || aa.Get("PC") != null || aa.Get("PV") != null || aa.Get("PI") != null))
                    return true;
        }
        return false;
    }
}
