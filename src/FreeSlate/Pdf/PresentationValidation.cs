namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class NavigationChecks
    {
        void Preferences(Dict catalog)
        {
            if (Value(catalog,"PageMode") is not (null or "UseNone" or "UseOutlines" or "UseThumbs" or "FullScreen" or "UseOC" or "UseAttachments"))
                Error("7.7.2","PageMode","Unknown page mode.");
            if (Value(catalog,"PageLayout") is not (null or "SinglePage" or "OneColumn" or "TwoColumnLeft" or "TwoColumnRight" or "TwoPageLeft" or "TwoPageRight"))
                Error("7.7.2","PageLayout","Unknown page layout.");
            if (Value(catalog,"ViewerPreferences") is not { } raw) return;
            if (raw is not Dict { Stream:null } prefs)
            {
                Error("12.2","Preferences","Expected a viewer preferences dictionary.");
                return;
            }
            report.ObjectNumber = prefs.Number ?? catalog.Number;
            object? Get(string key) => Value(prefs,key);
            foreach (var key in new[] {"HideToolbar","HideMenubar","HideWindowUI","FitWindow","CenterWindow","DisplayDocTitle","PickTrayByPDFSize"})
                if (Get(key) is not (null or bool)) Error("12.2","PreferenceFlag",$"Viewer preference {key} must be a boolean.");
            foreach (var key in new[] {"ViewArea","ViewClip","PrintArea","PrintClip"})
                if (Get(key) is not (null or "CropBox" or "MediaBox" or "TrimBox" or "BleedBox" or "ArtBox"))
                    Error("12.2","PreferenceBox",$"Expected a page boundary name for {key}.");
            if (Get("NonFullScreenPageMode") is not (null or "UseNone" or "UseOutlines" or "UseThumbs" or "UseOC") &&
                    !(file.Version=="2.0" && Get("NonFullScreenPageMode") is "UseAttachments") ||
                Get("Direction") is not (null or "L2R" or "R2L") ||
                Get("PrintScaling") is not (null or "None" or "AppDefault") ||
                Get("Duplex") is not (null or "Simplex" or "DuplexFlipShortEdge" or "DuplexFlipLongEdge"))
                Error("12.2","PreferenceName","Unrecognised viewer preference setting.");
            if (Get("NumCopies") is { } copies && !file.IntegerValue(copies,1))
                Error("12.2","CopyCount","NumCopies must be a positive integer.");
            if (Get("PrintPageRange") is { } pagesToPrint)
            {
                if (pagesToPrint is not object?[] ranges || ranges.Length%2 != 0)
                    Error("12.2","PrintRange","PrintPageRange must contain pairs of page numbers.");
                else for (int i=0;i<ranges.Length;i+=2)
                {
                    Charge();
                    var start = file.Resolve(ranges[i]);
                    var end = file.Resolve(ranges[i+1]);
                    if (!file.IntegerValue(start,1) || !file.IntegerValue(end,1) ||
                        (double)start! > (double)end! || (double)end! > pages.Count)
                        Error("12.2","PrintRange","Invalid one-based print page range.");
                }
            }
            if (file.Version=="2.0" && Get("Enforce") is { } enforced &&
                (enforced is not object?[] settings || settings.Any(x=>file.Resolve(x) is not "PrintScaling" || Get("PrintScaling") is not "None")))
                Error("12.2","PreferenceEnforce","Only an explicit PrintScaling of None may be enforced.");
            report.ObjectNumber = catalog.Number;
        }

        void PresentationNodes(object primary)
        {
            if (primary is not Dict { Stream:null } first)
            {
                Error("12.4.4.2","PresentationNode","PresSteps must identify a navigation node.");
                return;
            }
            // Traverse both directions. Prev may legitimately lead back
            // to a visited node and automatic advance may wrap around.
            var visited = new HashSet<Dict>();
            var queue = new Queue<Dict>();
            queue.Enqueue(first);
            int? saved = report.ObjectNumber;
            while (queue.TryDequeue(out var node))
            {
                Charge();
                if (!visited.Add(node)) continue;
                report.ObjectNumber = node.Number ?? saved;
                if (Value(node,"Type") is not (null or "NavNode") || Value(node,"Dur") is not (null or >= 0.0))
                    Error("12.4.4.2","PresentationNode","Invalid navigation node type or duration.");
                void Direction(string key,string edge)
                {
                    if (Value(node,key) is not { } raw) return;
                    Action(raw);
                    if (Value(node,edge) == null || report.Page is not int page || raw is not Dict action) return;
                    // Inspect the declared local actions without invoking them.
                    var pending = new Stack<Dict>();
                    var seen = new HashSet<Dict>();
                    pending.Push(action);
                    while (pending.TryPop(out var entry))
                    {
                        Charge();
                        if (!seen.Add(entry)) continue;
                        if (doc.ActionDestination(entry,page) is { } target && target.Page != page)
                        {
                            report.Advise("Presentation"+edge,
                                $"Omit {edge} when the {key} sequence navigates to another page.",node.Number,"12.4.4.2");
                            return;
                        }
                        if (Value(entry,"Next") is Dict next) pending.Push(next);
                        else foreach (var member in file.Array(entry.Get("Next")))
                        {
                            Charge();
                            if (file.Dictionary(member) is { } child) pending.Push(child);
                        }
                    }
                }
                Direction("NA","Next");
                Direction("PA","Prev");
                void Adjacent(string key,string inverse)
                {
                    if (Value(node,key) is not { } adjacent) return;
                    if (adjacent is not Dict { Stream:null } d)
                    {
                        Error("12.4.4.2","PresentationNode","A navigation node link must identify a dictionary.");
                        return;
                    }
                    if (Value(d,inverse) != node)
                        Error("12.4.4.2","PresentationLink","Inconsistent Next and Prev navigation links.");
                    queue.Enqueue(d);
                }
                Adjacent("Next","Prev");
                Adjacent("Prev","Next");
            }
            report.ObjectNumber = saved;
        }

        readonly HashSet<Dict> transitions = [];
        void CheckTransition(object raw)
        {
            if (raw is not Dict { Stream:null } d)
            {
                Error("12.4.4.1","Transition","Expected a transition dictionary.");
                return;
            }
            if (!transitions.Add(d)) return;
            int? saved = report.ObjectNumber;
            report.ObjectNumber = d.Number ?? saved;
            object? Get(string key) => Value(d,key);
            var style = Get("S") ?? "R";
            if (Get("Type") is not (null or "Trans") ||
                style is not ("Split" or "Blinds" or "Box" or "Wipe" or "Dissolve" or "Glitter" or "R" or
                              "Fly" or "Push" or "Cover" or "Uncover" or "Fade"))
                Error("12.4.4.1","TransitionStyle","Incorrect transition type or style.");
            if (Get("D") is not (null or >= 0.0))
                Error("12.4.4.1","TransitionDuration","Transition duration must be non-negative.");
            if (Get("Dm") is { } dimension && (style is not ("Split" or "Blinds") || dimension is not ("H" or "V")) ||
                Get("M") is { } motion && (style is not ("Split" or "Box" or "Fly") || motion is not ("I" or "O")))
                Error("12.4.4.1","TransitionMotion","The transition dimension or motion is invalid for this style.");
            if (Get("Di") is { } direction)
            {
                bool valid = direction switch
                {
                    0d or 270d => style is "Wipe" or "Glitter" or "Fly" or "Push" or "Cover" or "Uncover",
                    90d or 180d => style is "Wipe",
                    315d => style is "Glitter",
                    "None" => style is "Fly",
                    _ => false
                };
                if (!valid || file.Version == "2.0" && direction is double && !file.IsInteger(direction))
                    Error("12.4.4.1","TransitionDirection","Unexpected transition direction for this style.");
            }
            if (Get("SS") is { } scale && (style is not "Fly" || scale is not >= 0.0) ||
                Get("B") is { } opaque && (style is not "Fly" || opaque is not bool))
                Error("12.4.4.1","TransitionFly","Invalid scale or opaque flag for this transition.");
            report.ObjectNumber = saved;
        }
    }
}
