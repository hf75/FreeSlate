using System.Runtime.Versioning;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfScriptAdapter
{
    /// <summary>One realm for the named initializers, approved interactive
    /// scripts and scalar field edits of a single document. Pass it to a new
    /// ViewEvents session only on an explicit initialization request.</summary>
    public PdfDocumentScriptHost Document(Func<PdfActionNotice, bool> approve,
        Func<PdfFieldTrigger, bool> approveField, Action<PdfScriptResult> receive)
    {
        ArgumentNullException.ThrowIfNull(approve);
        ArgumentNullException.ThrowIfNull(approveField);
        ArgumentNullException.ThrowIfNull(receive);
        return new PdfDocumentScriptHost(directory, approve, approveField, receive);
    }
}

[SupportedOSPlatform("windows")]
public sealed class PdfDocumentScriptHost : IPdfActionHost, IPdfFieldHandler, IDisposable
{
    readonly string directory;
    readonly Func<PdfActionNotice, bool> approve;
    readonly Func<PdfFieldTrigger, bool> approveField;
    readonly Action<PdfScriptResult> receive;
    ScriptRealm? realm;
    object? grant;
    bool closed, interactive;
    int remaining = ScriptWire.ProgramLimit, count;

    internal PdfDocumentScriptHost(string directory, Func<PdfActionNotice, bool> approve,
        Func<PdfFieldTrigger, bool> approveField, Action<PdfScriptResult> receive)
        => (this.directory, this.approve, this.approveField, this.receive) =
            (directory, approve, approveField, receive);

    public bool Allow(PdfActionNotice action)
    {
        grant = null;
        if (closed || count >= 64 || action.Type != "JavaScript") return false;
        if (PdfScriptAdapter.Interactive(action)) interactive = true;
        else if (interactive || action.AnnotationIndex != null || action.Trigger != "JavaScript") return false;
        if (!approve(action)) return false;
        grant = action;
        return true;
    }

    public bool Allow(PdfFieldTrigger action)
    {
        grant = null;
        if (closed || count >= 64 || action.Trigger is not ("K" or "V" or "C" or "F") ||
            action.Field.Length > 1024 || action.Source.Length > 1024 || !approveField(action)) return false;
        interactive = true;
        grant = action;
        return true;
    }

    bool Take(object action, string? program)
    {
        var permitted = grant;
        grant = null;
        if (closed || permitted == null || !ReferenceEquals(permitted, action) || program == null ||
            program.Length > remaining || (remaining -= ScriptWire.Utf8.GetByteCount(program)) < 0 ||
            ++count > 64) return false;
        realm ??= new ScriptRealm(directory);
        return true;
    }

    public bool Handle(PdfActionRequest request)
    {
        try
        {
            if (!Take(request.Action, request.Script)) return false;
            var result = PdfScriptAdapter.Evaluate(realm!, request, "document", null);
            receive(result);
            return result.Accepted;
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    public PdfFieldResponse Handle(PdfFieldEvent request)
    {
        try
        {
            if (!Take(request.Action, request.Script) || request.Values.Count > 1 ||
                request.Values.FirstOrDefault()?.Length > 4096) return PdfFieldResponse.Reject;
            var action = request.Action;
            // Do not expose ReadField or any other host object to the script.
            var response = realm!.Call("document", new
            {
                @event = new
                {
                    type = "Field", trigger = action.Trigger, name = action.Field, source = action.Source,
                    willCommit = action.WillCommit, rc = true, value = request.Values.FirstOrDefault()
                }
            }, request.Script);
            if (!response.GetProperty("accepted").GetBoolean()) return PdfFieldResponse.Reject;
            var value = response.GetProperty("value");
            if (value.ValueKind == JsonValueKind.Null) return new PdfFieldResponse(true);
            string? result = value.ValueKind switch
            {
                JsonValueKind.String => value.GetString(),
                JsonValueKind.Number when value.TryGetDouble(out double n) && double.IsFinite(n) => value.GetRawText(),
                JsonValueKind.True or JsonValueKind.False => value.GetRawText(),
                _ => null
            };
            return result != null && result.Length <= 4096 && !result.Contains('\0')
                ? PdfFieldResponse.Replace(result) : PdfFieldResponse.Reject;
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
