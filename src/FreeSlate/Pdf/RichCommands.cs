namespace FreeSlate;

public sealed partial class PdfRichMediaSession
{
    /// <summary>Verify the target of an authorized RichMediaExecute request
    /// before an attached runtime handles its command. Object numbers alone
    /// cannot identify a document or distinguish two instances. With no TI
    /// this helper only selects an unambiguous single active instance.</summary>
    public bool AcceptsCommand(IPdfRichMediaRuntime owner, int instance, PdfActionRequest request)
    {
        ArgumentNullException.ThrowIfNull(owner);
        ArgumentNullException.ThrowIfNull(request);
        if (closed || invoking || !Active || Configuration is not int id || !ReferenceEquals(owner, runtime) ||
            request.Action.Type != "RichMediaExecute" || request.Script != null || request.Media == null) return false;
        var entries = Media.Configurations[id].Instances;
        if ((uint)instance >= entries.Count || entries[instance].Source == null) return false;
        var selected = entries[instance];
        if (entries.Count(entry => entry.Source == selected.Source) != 1) return false;
        return document.MatchRichCommand(index, request.Media, selected, entries.Count == 1);
    }
}

public sealed partial class PdfDocument
{
    internal bool MatchRichCommand(int index, PdfMediaCommand command, PdfRichInstance target, bool single)
    {
        if (disposed || !AccessRights.CanCopy || !ReferenceEquals(command.DocumentIdentity, file) ||
            command.Source is not { } action || file.Dictionary(action.Get("TA")) != MediaOwner(index))
            return false;
        var instance = file.Resolve(action.Get("TI"));
        return instance == null ? single : ReferenceEquals(instance, target.Source);
    }
}
