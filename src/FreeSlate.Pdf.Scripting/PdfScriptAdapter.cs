using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

/// <summary>Primitive, untrusted result data. Treat Value as text or a scalar,
/// never as a path, command, URL, markup or program.</summary>
public sealed record PdfScriptResult(PdfActionNotice Action, bool Accepted, JsonElement Value);

/// <summary>Explicit factory for separately deployed Windows worker processes.
/// The trusted application supplies the absolute worker directory and the
/// permission callbacks. Create a fresh host for each user action or model.</summary>
[SupportedOSPlatform("windows")]
public sealed partial class PdfScriptAdapter
{
    readonly string directory;

    public PdfScriptAdapter(string trustedWorkerDirectory)
    {
        ScriptBoundary.CheckPlatform();
        directory = WorkerDirectory.LocalPath(trustedWorkerDirectory);
    }

    /// <summary>Handle user-triggered JavaScript or a separately approved
    /// rendition script. Any other action and document-open requests are denied.</summary>
    public IPdfActionHost Actions(Func<PdfActionNotice, bool> approve, Action<PdfScriptResult> receive)
    {
        ArgumentNullException.ThrowIfNull(approve);
        ArgumentNullException.ThrowIfNull(receive);
        return new ActionHost(directory, approve, receive);
    }

    /// <summary>Choose one local presentation by its exact name. The caller
    /// decides whether to display the returned local slideshow content.</summary>
    public IPdfSlideShowHost Slides(Func<PdfActionNotice, bool> approve, Func<PdfSlideShowContent, bool> start)
    {
        ArgumentNullException.ThrowIfNull(approve);
        ArgumentNullException.ThrowIfNull(start);
        return new SlideHost(directory, approve, start);
    }

    static void CheckProgram(string text)
    {
        if (text.Length > ScriptWire.ProgramLimit || ScriptWire.Utf8.GetByteCount(text) > ScriptWire.ProgramLimit)
            throw new InvalidDataException("PDF script size limit.");
    }

    internal static string Decode(ReadOnlyMemory<byte> program)
    {
        var bytes = program.Span;
        if (bytes.Length > ScriptWire.ProgramLimit) throw new InvalidDataException("PDF script size limit.");
        var text = bytes.StartsWith("\uFEFF"u8) ? ScriptWire.Utf8.GetString(bytes[3..]) :
            bytes.StartsWith((ReadOnlySpan<byte>)[0xfe, 0xff]) ?
                new UnicodeEncoding(true, false, true).GetString(bytes[2..]) :
                ScriptWire.Utf8.GetString(bytes);
        CheckProgram(text);
        return text;
    }

    internal static bool Interactive(PdfActionNotice notice) => notice.AnnotationIndex is >= 0 &&
        notice.Trigger is "A" or "D" or "U" or "Next";

    static PdfScriptResult Evaluate(string directory, PdfActionRequest request, string[]? presentations)
    {
        string program = request.Script ?? throw new InvalidDataException("Missing action script.");
        CheckProgram(program);
        using var realm = new ScriptRealm(directory);
        return Evaluate(realm, request, presentations == null ? "action" : "slides", presentations);
    }

    internal static PdfScriptResult Evaluate(ScriptRealm realm, PdfActionRequest request, string operation,
        string[]? presentations)
    {
        var notice = request.Action;
        var data = new
        {
            @event = new
            {
                type = notice.Type, trigger = notice.Trigger, page = notice.Page, annotation = notice.AnnotationIndex,
                name = operation == "fdf" ? request.Name : null, rc = true, value = (string?)null
            },
            presentations
        };
        var response = realm.Call(operation, data, request.Script!);
        var value = response.GetProperty("value");
        if (value.ValueKind switch
        {
            JsonValueKind.Null or JsonValueKind.True or JsonValueKind.False => false,
            JsonValueKind.Number => !value.TryGetDouble(out var number) || !double.IsFinite(number),
            JsonValueKind.String => value.GetString()!.Length > 4096,
            _ => true
        }) throw new InvalidDataException("Invalid action result.");
        return new PdfScriptResult(notice, response.GetProperty("accepted").GetBoolean(), value.Clone());
    }

    sealed class ActionHost(string directory, Func<PdfActionNotice, bool> approve, Action<PdfScriptResult> receive)
        : IPdfActionHost
    {
        PdfActionNotice? rendition, script;
        int remaining = 16;

        public bool Allow(PdfActionNotice notice)
        {
            var previous = rendition;
            rendition = script = null;
            if (remaining <= 0 || !Interactive(notice) ||
                notice.Type is not ("JavaScript" or "Rendition") || !approve(notice)) return false;
            if (notice.Type == "Rendition") rendition = notice;
            else
            {
                script = notice;
                if (previous != null && previous with { Type = "JavaScript" } == notice) rendition = previous;
            }
            return true;
        }

        public bool Handle(PdfActionRequest request)
        {
            var grant = script;
            var media = rendition;
            script = rendition = null;
            if (grant == null || request.Script == null ||
                (!ReferenceEquals(request.Action, grant) && !ReferenceEquals(request.Action, media)) ||
                remaining-- <= 0) return false;
            var result = Evaluate(directory, request, null);
            receive(result);
            return result.Accepted;
        }
    }

    sealed class SlideHost(string directory, Func<PdfActionNotice, bool> approve, Func<PdfSlideShowContent, bool> start)
        : IPdfSlideShowHost
    {
        PdfActionNotice? grant;
        PdfAlternatePresentation? selected;
        int remaining = 16;

        public bool Allow(PdfActionNotice action)
        {
            selected = null;
            grant = null;
            if (remaining <= 0 || action.Type != "JavaScript" || !Interactive(action) || !approve(action))
                return false;
            grant = action;
            return true;
        }

        public string? Select(PdfActionRequest script, IReadOnlyList<PdfAlternatePresentation> presentations)
        {
            var notice = grant;
            grant = null;
            selected = null;
            if (notice == null || !ReferenceEquals(notice, script.Action) || script.Script == null ||
                presentations.Count is < 1 or > 256 || remaining-- <= 0) return null;
            var names = new List<string>();
            int left = 16384;
            foreach (var presentation in presentations)
            {
                if (presentation.Root is not { Local: true }) continue;
                if (presentation.Name.Length is 0 or > 4096 || (left -= presentation.Name.Length) < 0) return null;
                names.Add(presentation.Name);
            }
            if (names.Count == 0) return null;
            var result = Evaluate(directory, script, [.. names]);
            if (!result.Accepted || result.Value.ValueKind != JsonValueKind.String) return null;
            string name = result.Value.GetString()!;
            var matches = presentations.Where(p => p.Name == name).Take(2).ToArray();
            if (matches.Length != 1 || matches[0].Root is not { Local: true }) return null;
            selected = matches[0];
            return name;
        }

        public bool Start(PdfSlideShowContent content)
        {
            var expected = selected;
            selected = null;
            return expected != null && ReferenceEquals(expected, content.Presentation) && start(content);
        }
    }
}
