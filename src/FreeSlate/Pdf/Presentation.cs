using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One fully selected presentation state. Time until the next
/// automatic step excludes the visual transition into this state.</summary>
public sealed record PdfPresentationFrame(int Page, int? NodeObjectNumber, double? AdvanceAfterSeconds,
    PdfPageTransition? Transition, IReadOnlyList<PdfViewEvent> Events)
{
    public bool HasNode { get; internal init; }
}

public sealed partial class PdfDocument
{
    bool presenting;

    /// <summary>Enter presentation mode and execute the primary navigation
    /// node of the selected page. Dispose the session to restore layer state.</summary>
    public Presentation StartPresentation(int page = 1, IPdfActionHost? host = null)
    {
        _ = Page(page);
        if (activeLayerUsage != "View" || presenting || inActionCallback)
            throw new InvalidOperationException("Presentation requires an independent view.");
        return new(this,page,host);
    }

    /// <summary>12.4.4.2. The caller advances a monotonic clock only after
    /// painting each transition. Dur values are independent for pages and nodes.</summary>
    public sealed class Presentation : IDisposable
    {
        readonly PdfDocument doc;
        readonly ViewEvents activity;
        readonly IPdfActionHost? host;
        readonly PdfLayerState saved;
        Dict? node;
        int current;
        bool closed, busy;
        double? pageDelay, nodeDelay;
        public PdfPresentationFrame Frame { get; private set; }

        internal Presentation(PdfDocument document, int page, IPdfActionHost? handler)
        {
            doc = document;
            host = handler;
            saved = doc.CaptureLayerState();
            activity = doc.CreateViewEvents(host);
            doc.presenting = true;
            try { Frame = Move(page,false,false)!; }
            catch
            {
                doc.presenting = false;
                doc.RestoreLayerState(saved);
                throw;
            }
        }

        public PdfPresentationFrame GoTo(int page)
        {
            _ = doc.Page(page);
            return Move(page,false,false)!;
        }

        /// <summary>Take at most one step. At a document boundary without a
        /// neighbouring node or a navigation action the current node stays put.</summary>
        public PdfPresentationFrame? Step(bool backward = false) => Move(0,backward,false);

        /// <summary>Advance by wall-clock seconds, ignoring any overshoot.
        /// Limiting this call to one step prevents a zero-duration loop.</summary>
        public PdfPresentationFrame? Elapse(double seconds)
        {
            Check();
            if (!(seconds >= 0) || !double.IsFinite(seconds)) throw new ArgumentOutOfRangeException(nameof(seconds));
            if (pageDelay != null) pageDelay -= seconds;
            if (nodeDelay != null) nodeDelay -= seconds;
            if (pageDelay <= 0 || nodeDelay <= 0)
                return Move(0,false,pageDelay <= 0 && (nodeDelay == null || pageDelay <= nodeDelay));
            return null;
        }

        void Check()
        {
            ObjectDisposedException.ThrowIf(doc.disposed || closed,this);
            if (busy || doc.inActionCallback) throw new InvalidOperationException("Reentrant PDF presentation step.");
        }

        PdfPresentationFrame? Move(int requested, bool backward, bool pageOnly)
        {
            Check();
            var log = new List<PdfViewEvent>();
            var file = doc.file;
            int increment = backward ? -1 : 1;
            string trigger = backward ? "PA" : "NA", edge = backward ? "Prev" : "Next";
            PdfPageTransition? effect = null;
            int? Execute(Dict source,int page)
            {
                if (source.Get(trigger) is not { } raw) return null;
                var result = doc.RunLocalActions(raw,page,route:host == null ? null : new(host,trigger,null));
                log.Add(new(trigger,page,null,result));
                if (result.Transitions.LastOrDefault() is { } trans) effect = trans;
                return result.Destination?.Page;
            }
            double? Delay(Dict? d) => file.Resolve(d?.Get("Dur")) is double n and >= 0 && double.IsFinite(n) ? n : null;
            PdfPresentationFrame Complete()
            {
                nodeDelay = Delay(node);
                double? delay = pageDelay == null ? nodeDelay : nodeDelay == null ? pageDelay :
                    Math.Min(pageDelay.Value,nodeDelay.Value);
                return Frame = new(current,node?.Number,delay,effect,log) { HasNode = node != null };
            }
            busy = true;
            try
            {
                if (requested == 0 && !pageOnly && node != null)
                {
                    if (Execute(node,current) is int target && target != current) requested = target;
                    else if (file.Dictionary(node.Get(edge)) is { } adjacent)
                    {
                        node = adjacent;
                        return Complete();
                    }
                }
                if (requested == 0) requested = current+increment;
                if (requested < 1 || requested > doc.PageCount)
                {
                    // EC3 #304. A blocked edge leaves the current node
                    // in place. Only retire the clock that actually expired.
                    if (pageOnly) pageDelay = null;
                    else if (nodeDelay <= 0) nodeDelay = null;
                    double? remaining = pageDelay == null ? nodeDelay : nodeDelay == null ? pageDelay :
                        Math.Max(0,Math.Min(pageDelay.Value,nodeDelay.Value));
                    if (remaining < 0) remaining = 0;
                    if (log.Count == 0)
                    {
                        Frame = Frame with { AdvanceAfterSeconds = remaining };
                        return null;
                    }
                    return Frame = new(current,node?.Number,remaining,effect,log) { HasNode = node != null };
                }

                var visited = new HashSet<int>();
                while (true)
                {
                    if (visited.Count >= 64 || !visited.Add(requested))
                        throw new InvalidDataException("Cyclic PDF presentation navigation.");
                    var page = doc.Page(requested).Page;
                    var state = activity.Show(requested, openAction:false);
                    log.AddRange(state.Events);
                    if (state.Destination is { } dest && dest.Page != requested)
                    {
                        requested = dest.Page;
                        continue;
                    }
                    var primary = file.Dictionary(page.Get("PresSteps"));
                    if (primary != null && Execute(primary,requested) is int target && target != requested)
                    {
                        requested = target;
                        continue;
                    }
                    current = requested;
                    // An absent entry edge does not erase the primary node.
                    // It may still have the reverse link or a timed action.
                    node = file.Dictionary(primary?.Get(edge)) ?? primary;
                    pageDelay = Delay(page);
                    effect = doc.PageTransition(current) ?? effect;
                    return Complete();
                }
            }
            finally { busy = false; }
        }

        public void Dispose()
        {
            if (closed) return;
            if (busy || doc.inActionCallback) throw new InvalidOperationException("Cannot end an active PDF presentation step.");
            closed = true;
            try
            {
                if (!doc.disposed) activity.Close();
            }
            finally
            {
                doc.presenting = false;
                if (!doc.disposed) doc.RestoreLayerState(saved);
            }
        }
    }
}
