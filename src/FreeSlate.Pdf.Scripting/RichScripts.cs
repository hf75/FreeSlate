using System.Runtime.Versioning;
using System.Text.Json;

namespace FreeSlate.Pdf.Scripting;

public sealed partial class PdfScriptAdapter
{
    /// <summary>Use one runtime per annotation. Dispose it with the annotation.
    /// The callback receives the ordered local asset indices before extraction.</summary>
    public PdfRichScriptRuntime RichMedia(Func<int, int, IReadOnlyList<int>, bool> approve)
    {
        ArgumentNullException.ThrowIfNull(approve);
        return new PdfRichScriptRuntime(directory, approve);
    }
}

[SupportedOSPlatform("windows")]
public sealed partial class PdfRichScriptRuntime : IPdfRichMediaRuntime, IDisposable
{
    readonly string directory;
    readonly Func<int, int, IReadOnlyList<int>, bool> approve;
    readonly List<string> pending = [];
    ScriptRealm? realm;
    int mediaIndex, configuration, expected, remaining;
    bool closed;

    internal PdfRichScriptRuntime(string directory, Func<int, int, IReadOnlyList<int>, bool> approve)
        => (this.directory, this.approve) = (directory, approve);

    public bool AllowScripts(int mediaIndex, int configuration, IReadOnlyList<int?> assets)
    {
        ObjectDisposedException.ThrowIf(closed, this);
        Reset();
        if (mediaIndex < 0 || configuration < 0 || assets.Count is < 1 or > 32 ||
            assets.Any(i => i is null or < 0)) return false;
        var ids = Array.AsReadOnly(assets.Select(i => i!.Value).ToArray());
        if (!approve(mediaIndex, configuration, ids)) return false;
        this.mediaIndex = mediaIndex;
        this.configuration = configuration;
        expected = ids.Count;
        remaining = ScriptWire.ProgramLimit;
        return true;
    }

    public void ExecuteScript(int position, ReadOnlyMemory<byte> program)
    {
        ObjectDisposedException.ThrowIf(closed, this);
        try
        {
            if (expected == 0 || pending.Count != position) throw new UnauthorizedAccessException();
            var text = PdfScriptAdapter.Decode(program);
            if ((remaining -= ScriptWire.Utf8.GetByteCount(text)) < 0)
                throw new InvalidDataException("RichMedia script size limit.");
            pending.Add(text);
            if (pending.Count != expected) return;
            // Deliver the complete list to one realm. Denial, missing assets and
            // malformed batches cannot leave a previous realm running.
            expected = 0;
            realm = new ScriptRealm(directory);
            RequireSuccess(realm.Call("rich", new { mediaIndex, configuration }, pending.ToArray()));
            pending.Clear();
        }
        catch
        {
            Reset();
            throw;
        }
    }

    public void LoadState(PdfRichInstance instance, PdfRichState state)
    {
        ObjectDisposedException.ThrowIf(closed, this);
        if (realm == null) return;
        try
        {
            if (state.Instance < 0 || (state.Text == null) == (state.Bytes == null) ||
                state.Text?.Length > 16384 || state.Bytes?.Length > 16384 || state.Node?.Length > 1024)
                throw new InvalidDataException("Invalid input state.");
            RequireSuccess(realm.Call("load", new
            {
                index = state.Instance, text = state.Text, bytes = state.Bytes, node = state.Node
            }));
        }
        catch
        {
            Reset();
            throw;
        }
    }

    public PdfRichState? SaveState(int index, PdfRichInstance instance)
    {
        ObjectDisposedException.ThrowIf(closed, this);
        if (realm == null) return null;
        try
        {
            if (index < 0) throw new ArgumentOutOfRangeException(nameof(index));
            var value = realm.Call("save", index);
            if (value.ValueKind == JsonValueKind.Null) return null;
            string? node = null, text = null;
            byte[]? bytes = null;
            foreach (var item in value.EnumerateObject())
                switch (item.Name)
                {
                    case "index" when item.Value.GetInt32() == index: break;
                    case "text": text = item.Value.GetString(); break;
                    case "bytes":
                        if (item.Value.ValueKind != JsonValueKind.Null) bytes = item.Value.GetBytesFromBase64();
                        break;
                    case "node": node = item.Value.GetString(); break;
                    default: throw new InvalidDataException("Unexpected RichMedia state property.");
                }
            if ((text == null) == (bytes == null) || text?.Length > 16384 || bytes?.Length > 16384 ||
                node?.Length > 1024) throw new InvalidDataException("Invalid RichMedia state.");
            return new PdfRichState(index, text, bytes) { Node = node };
        }
        catch
        {
            Reset();
            throw;
        }
    }

    static void RequireSuccess(JsonElement value)
    {
        if (value.ValueKind != JsonValueKind.True) throw new InvalidDataException("RichMedia script operation failed.");
    }

    void Reset()
    {
        binding = null;
        expected = remaining = 0;
        pending.Clear();
        var previous = realm;
        realm = null;
        previous?.Dispose();
    }

    public void Dispose()
    {
        if (closed) return;
        closed = true;
        Reset();
    }
}
