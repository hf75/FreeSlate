namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfRichScriptRuntime
{
    (PdfRichMediaSession Session, int Instance)? binding;

    /// <summary>Bind the active 3D realm to one instance in the annotation.
    /// Create a separate session and runtime for another 3D instance. The
    /// command name is a data key and never forms part of script source.</summary>
    public IPdfActionHost Commands(PdfRichMediaSession session, int instance, Func<PdfActionNotice, bool> approve)
    {
        ArgumentNullException.ThrowIfNull(session);
        ArgumentNullException.ThrowIfNull(approve);
        ObjectDisposedException.ThrowIf(closed, this);
        if (realm == null || !session.Active || session.Configuration != configuration)
            throw new InvalidOperationException("The selected configuration has no active script realm.");
        var entries = session.Media.Configurations[configuration].Instances;
        if ((uint)instance >= entries.Count || entries[instance].Subtype != "3D")
            throw new ArgumentOutOfRangeException(nameof(instance));
        if (binding != null && binding != (session, instance))
            throw new InvalidOperationException("This realm already belongs to a different instance.");
        binding = (session, instance);
        return new CommandHost(this, realm, session, instance, approve);
    }

    sealed class CommandHost(PdfRichScriptRuntime owner, ScriptRealm context, PdfRichMediaSession session,
        int instance, Func<PdfActionNotice, bool> approve) : IPdfActionHost
    {
        PdfActionNotice? grant;

        bool Active => session.Active && session.Configuration == owner.configuration &&
            ReferenceEquals(context, owner.realm) && owner.binding == (session, instance);

        public bool Allow(PdfActionNotice action)
        {
            grant = null;
            if (!Active || action.Type != "RichMediaExecute" || !PdfScriptAdapter.Interactive(action) ||
                !approve(action)) return false;
            grant = action;
            return true;
        }

        public bool Handle(PdfActionRequest request)
        {
            var allowed = grant;
            grant = null;
            if (allowed == null || !ReferenceEquals(allowed, request.Action) || !Active ||
                !session.AcceptsCommand(owner, instance, request) || request.Media is not { } command ||
                command.Operation.Length is < 1 or > 128 || command.Operation.Contains('\0') ||
                command.Operation is "__input" or "onLoadState" or "onSaveState" ||
                command.Arguments.Count > 128) return false;
            int left = 16384;
            foreach (var argument in command.Arguments)
                if (argument switch
                {
                    bool => false,
                    double n => !double.IsFinite(n),
                    string s => s.Length > 4096 || (left -= s.Length) < 0,
                    _ => true
                }) return false;
            try
            {
                return context.Call("command", new { name = command.Operation, args = command.Arguments })
                    .GetBoolean();
            }
            catch
            {
                owner.Reset();
                throw;
            }
        }
    }
}
