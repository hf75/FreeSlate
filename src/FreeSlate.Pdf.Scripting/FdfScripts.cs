using System.Runtime.Versioning;

namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfScriptAdapter
{
    /// <summary>Create one host per explicit FDF import. Dispose it immediately
    /// after the import. Only the four FDF phases can use this realm.</summary>
    public PdfFdfScriptHost FdfActions(Func<PdfActionNotice, bool> approve, Action<PdfScriptResult> receive)
    {
        ArgumentNullException.ThrowIfNull(approve);
        ArgumentNullException.ThrowIfNull(receive);
        return new PdfFdfScriptHost(directory, approve, receive);
    }
}

[SupportedOSPlatform("windows")]
public sealed class PdfFdfScriptHost : IPdfActionHost, IDisposable
{
    readonly string directory;
    readonly Func<PdfActionNotice, bool> approve;
    readonly Action<PdfScriptResult> receive;
    PdfActionNotice? grant;
    ScriptRealm? realm;
    int phase, remaining = ScriptWire.ProgramLimit, count;
    bool closed;

    internal PdfFdfScriptHost(string directory, Func<PdfActionNotice, bool> approve, Action<PdfScriptResult> receive)
        => (this.directory, this.approve, this.receive) = (directory, approve, receive);

    public bool Allow(PdfActionNotice action)
    {
        if (closed) return false;
        int next = action.Trigger switch
        {
            "FDF.Doc" => 1,
            "FDF.Before" => 2,
            "FDF.After" => 3,
            "FDF.AfterPermsReady" => 4,
            _ => 0
        };
        try
        {
            if (grant != null || action.Type != "JavaScript" || action.AnnotationIndex != null ||
                next == 0 || next < phase || next == phase && next != 1 || ++count > 32 || !approve(action))
            {
                Dispose();
                return false;
            }
            phase = next;
            grant = action;
            return true;
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public bool Handle(PdfActionRequest request)
    {
        if (closed) return false;
        try
        {
            if (grant == null || !ReferenceEquals(grant, request.Action) || request.Script == null ||
                request.Name?.Length > 1024 || request.Script.Length > remaining ||
                (remaining -= ScriptWire.Utf8.GetByteCount(request.Script)) < 0)
            {
                Dispose();
                return false;
            }
            grant = null;
            realm ??= new ScriptRealm(directory);
            var result = PdfScriptAdapter.Evaluate(realm, request, "fdf", null);
            receive(result);
            if (!result.Accepted || phase == 4) Dispose();
            return result.Accepted;
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        if (closed) return;
        closed = true;
        grant = null;
        realm?.Dispose();
    }
}
