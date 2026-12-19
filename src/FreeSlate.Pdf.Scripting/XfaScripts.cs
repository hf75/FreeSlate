using System.Runtime.Versioning;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfScriptAdapter
{
    /// <summary>One opt-in rendering-script host per explicit XFA open.
    /// The caller grants the page regeneration separately.</summary>
    public PdfXfaOpeningScripts XfaOpening(Func<PdfXfaScriptNotice, bool> approve)
    {
        ArgumentNullException.ThrowIfNull(approve);
        return new PdfXfaOpeningScripts(directory, approve);
    }
}

[SupportedOSPlatform("windows")]
public sealed class PdfXfaOpeningScripts : IPdfXfaRenderingScripts, IDisposable
{
    readonly string directory;
    readonly Func<PdfXfaScriptNotice, bool> approve;
    ScriptRealm? realm;
    PdfXfaScriptNotice? grant;
    bool closed;

    internal PdfXfaOpeningScripts(string directory, Func<PdfXfaScriptNotice, bool> approve)
        => (this.directory, this.approve) = (directory, approve);

    public bool Allow(PdfXfaScriptNotice action)
    {
        grant = null;
        if (closed || action.Activity is not ("calculate" or "initialize" or "validate" or "breakBefore" or "breakAfter") ||
            action.ContentType.ToLowerInvariant() is not ("application/x-javascript" or "application/javascript" or
                "text/javascript") || !approve(action))
        {
            Dispose();
            return false;
        }
        grant = action;
        return true;
    }

    public PdfXfaScriptResult Run(PdfXfaScriptRequest request)
    {
        ObjectDisposedException.ThrowIf(closed, this);
        var allowed = grant;
        grant = null;
        try
        {
            if (allowed == null || !ReferenceEquals(allowed, request.Action)) throw new UnauthorizedAccessException();
            if (request.RawValue?.Length > 4096 || request.Script.Length > ScriptWire.ProgramLimit ||
                ScriptWire.Utf8.GetByteCount(request.Script) > ScriptWire.ProgramLimit)
                throw new InvalidDataException("XFA opening data limit.");
            realm ??= new ScriptRealm(directory);
            var reply = realm.Call("xfa", new
            {
                instance = allowed.Instance, activity = allowed.Activity,
                rawValue = request.RawValue, presence = request.Presence
            }, request.Script);
            if (allowed.Activity is "validate" or "breakBefore" or "breakAfter")
            {
                if (!reply.TryGetProperty("decision", out var test) ||
                    test.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
                    throw new InvalidDataException("An XFA decision must be Boolean.");
                return new(Decision: test.GetBoolean());
            }
            if (!reply.TryGetProperty("value", out var value) || !reply.TryGetProperty("presence", out var presence) ||
                presence.ValueKind != JsonValueKind.String)
                throw new InvalidDataException("Invalid XFA opening result.");
            string? text = value.ValueKind switch
            {
                JsonValueKind.Null => request.RawValue == null ? null : "",
                JsonValueKind.String => value.GetString(),
                JsonValueKind.Number when value.TryGetDouble(out double n) && double.IsFinite(n) => value.GetRawText(),
                JsonValueKind.True => "1",
                JsonValueKind.False => "0",
                _ => throw new InvalidDataException("Unsupported XFA script value.")
            };
            var display = presence.GetString();
            if (text?.Length > 4096 || display is not ("visible" or "invisible" or "hidden" or "inactive"))
                throw new InvalidDataException("Invalid XFA opening change.");
            return new(Value: text == request.RawValue ? null : text,
                Presence: display == request.Presence ? null : display);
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
