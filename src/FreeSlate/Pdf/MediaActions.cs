using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Apply a media command already authorised by IPdfActionHost.Allow.
    /// This fallback does not execute rendition scripts. It changes local playback
    /// clocks only. The caller implements the actual audio/video presentation.</summary>
    public bool ApplyMediaCommand(PdfActionRequest request, Func<PdfMediaPlan,PdfMediaTiming?> probe,
        out PdfMediaSession? result, PdfMediaEnvironment? environment = null, CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(probe);
        CheckExtraction();
        token.ThrowIfCancellationRequested();
        result = null;
        if (request.Media is not { Source:{ } action } command || command.DocumentIdentity != file ||
            request.Script != null || request.Action.Type is not ("Sound" or "Rendition" or "Movie")) return false;
        string type = request.Action.Type;
        var target = file.Dictionary(action.Get(type switch { "Sound" => "Sound", "Movie" => "Annotation", _ => "AN" }));
        _ = Media;
        int selected = -1;
        for (int i = 0; i < mediaOwners.Count; i++)
        {
            var item = Media[i];
            bool match = type switch
            {
                "Sound" => item.Type is "Sound" or "SoundAction" && target != null && mediaStreams[i].Contains(target),
                "Rendition" => item.Type == "Screen" && mediaOwners[i] == target,
                _ => item.Type == "Movie" && item.Page == request.Action.Page &&
                    (target == null ? command.Title != null && item.Title == command.Title : mediaOwners[i] == target)
            };
            if (!match) continue;
            if (type!="Sound" || mediaOwners[i]==action || item.Page==request.Action.Page &&
                item.AnnotationIndex==request.Action.AnnotationIndex)
            {
                selected=i;
                break;
            }
            if (selected<0) selected=i;
        }
        if (selected < 0) return false;
        if (type == "Rendition")
        {
            // 12.6.4.14. A hidden screen can be a valid target. Its P and
            // membership of the page's annotation array must still agree.
            var page = Page(Media[selected].Page).Page;
            if (target == null || file.Dictionary(target.Get("P")) != page ||
                !file.Array(page.Get("Annots")).Any(item => file.Dictionary(item) == target)) return false;
        }
        var previous = mediaSessions.FirstOrDefault(s => s.Timeline.Plan.MediaIndex == selected &&
            s.State is PdfPlaybackState.Playing or PdfPlaybackState.Paused);
        result = previous;
        switch (command.Operation)
        {
            case "Pause": previous?.Pause(); return true;
            case "Resume":
                if (previous?.State == PdfPlaybackState.Paused) previous.Play();
                return true;
            case "Stop": previous?.Stop(); result = null; return true;
            case "PlayOrResume" when previous != null:
                if (previous.State == PdfPlaybackState.Paused) previous.Play();
                return true;
            case "Play" or "PlayOrResume": break;
            default: return false;
        }

        if (type != "Sound") previous?.Stop();
        result = null;
        var chooser = new MediaChooser(this,selected,environment ?? new(),token);
        foreach (var choice in chooser.ReadAction(action))
        {
            token.ThrowIfCancellationRequested();
            if (choice.Plan is not { } plan) continue;
            try
            {
                if (probe(plan) is not { } timing) continue;
                result = OpenMedia(plan,timing);
                if (type == "Sound" && !plan.Mix)
                    foreach (var other in mediaSessions)
                        if (other != result && Media[other.Timeline.Plan.MediaIndex].Type is "Sound" or "SoundAction")
                            other.Stop();
                result.Activate();
                return true;
            }
            catch (NotSupportedException) { }
        }
        return false;
    }

    sealed partial class MediaChooser
    {
        internal IReadOnlyList<PdfMediaCandidate> ReadAction(Dict action)
        {
            try
            {
                switch (Name(action,"S"))
                {
                    case "Rendition": Visit(file.Dictionary(action.Get("R")), action); break;
                    case "Movie": Movie(); break;
                    case "Sound" when Asset(file.Dictionary(action.Get("Sound"))) is int asset: Sound(asset,action); break;
                }
            }
            catch (Nonviable ex) { Add(new(action.Number,null,ex.Message,null)); }
            return candidates;
        }
    }
}
