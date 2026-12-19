namespace FreeSlate;

/// <summary>Optional local host for a 3D stream's OnInstantiate script.
/// The host is responsible for sandboxing and interpreting untrusted script
/// bytes. The built-in reader and viewer do not install such a host.</summary>
public interface IPdfArtworkRuntime
{
    /// <summary>Called before loading any program bytes. Denial keeps them inert.</summary>
    bool AllowScript(PdfArtwork artwork);

    /// <summary>Create one isolated execution context per 3D stream instance.
    /// The returned context persists until uninstantiation or final disposal.</summary>
    IPdfArtworkScript Instantiate(PdfArtwork artwork,ReadOnlyMemory<byte> program);
}

/// <summary>Programmatic node changes supplied by an authorized local host.
/// Initial updates run once, even when the activation requests an instantiated
/// but non-animated model. Frame receives elapsed seconds from the host clock.</summary>
public interface IPdfArtworkScript : IDisposable
{
    IReadOnlyList<PdfArtworkNode> Initial { get; }
    bool Animated { get; }
    IReadOnlyList<PdfArtworkNode> Frame(double elapsed);
}

public sealed partial class PdfDocument
{
    internal byte[] ReadArtworkProgram(PdfArtwork artwork)
    {
        CheckExtraction();
        if (artwork.RichSource!=null || artwork.Stream==null ||
            file.Dictionary(artwork.Stream.Get("OnInstantiate")) is not { Stream:not null } program ||
            program.Get("F")!=null || !file.DataAvailable(program))
            throw new InvalidDataException("A local 3D instantiation stream is required.");
        CheckMediaGrant(artwork.Stream);
        CheckMediaGrant(program);
        var data=DecodeMedia(program);
        if (data.Length>4*1024*1024) throw new InvalidDataException("3D instantiation program size limit.");
        return data.ToArray();
    }
}

sealed partial class ArtworkInstance
{
    internal IPdfArtworkRuntime? ScriptHost;
    internal IPdfArtworkScript? Script;
    internal bool Animated,Invoking;

    internal void ReleaseScript()
    {
        var program=Script;
        Script=null;
        ScriptHost=null;
        Animated=false;
        if (program==null) return;
        Invoking=true;
        try { program.Dispose(); }
        finally { Invoking=false; }
    }
}

public sealed partial class PdfArtworkSession
{
    IPdfArtworkRuntime? runtime;
    public bool ScriptPlaying { get; private set; }
    bool CanRunScript => state.Animated && runtime!=null && ReferenceEquals(runtime,state.ScriptHost);

    /// <summary>Opt in to a local, caller-supplied runtime before instantiation.
    /// In a shared 3DRef, use the same host for each authorized annotation.
    /// Attaching a runtime never reruns an already instantiated stream.</summary>
    public void AttachRuntime(IPdfArtworkRuntime host)
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        ArgumentNullException.ThrowIfNull(host);
        if (Active || StaticOutput || Artwork.RichSource!=null || runtime!=null)
            throw new InvalidOperationException("The 3D runtime must be assigned once before activation.");
        runtime=host;
    }

    void CheckCallback()
    {
        if (state.Invoking) throw new InvalidOperationException("A 3D host callback cannot reenter the instance.");
    }

    void InitializeScript()
    {
        if (runtime==null || !Artwork.HasScript || StaticOutput) return;
        state.Invoking=true;
        try
        {
            if (!runtime.AllowScript(Artwork)) return;
            var bytes=document.ReadArtworkProgram(Artwork);
            state.Script=runtime.Instantiate(Artwork,bytes) ??
                throw new InvalidDataException("The 3D host returned no program instance.");
            state.ScriptHost=runtime;
            state.Animated=state.Script.Animated;
            ApplyFrame(state.Script.Initial);
        }
        finally { state.Invoking=false; }
    }

    /// <summary>Advance just the authorized program. After a DIS L request the
    /// host can explicitly continue an inactive instance when no other view is
    /// active. There is no background timer. Ordinary active Tick advances both
    /// the program and any native keyframes.</summary>
    public void TickScript(double elapsed)
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        if (!double.IsFinite(elapsed) || elapsed<0) throw new ArgumentOutOfRangeException(nameof(elapsed));
        if (!CanRunScript || state.Status!="L" ||
            (Active ? !ScriptPlaying : Artwork.OnDeactivate!="L" || state.Sessions.Any(s=>s.Active))) return;
        state.Invoking=true;
        try { ApplyFrame(state.Script!.Frame(elapsed)); }
        finally { state.Invoking=false; }
    }

    void ApplyFrame(IReadOnlyList<PdfArtworkNode> updates)
    {
        if (updates==null || updates.Count is <0 or >4096)
            throw new InvalidDataException("Invalid 3D program update count.");
        int count=updates.Count;
        if (count==0) return;
        // A bad frame must not leak the valid prefix into a shared model.
        var prior=new Dictionary<string,PdfArtworkNode?>(StringComparer.Ordinal);
        try
        {
            for (int i=0;i<count;i++)
            {
                var node=updates[i];
                if (node==null || node.Name is not { Length:>0 and <=4096 } || node.Instance!=null ||
                    node.Matrix is { Finite:false } ||
                    node.Opacity is double a && (!double.IsFinite(a) || a<0 || a>1) ||
                    node.Mode is { } m && (!PdfArtworkMode.Known(m.Type) || !m.Auxiliary.Finite ||
                        m.Face is { Finite:false } || !double.IsFinite(m.Opacity) || m.Opacity is <0 or >1 ||
                        !double.IsFinite(m.Crease) || m.Crease is <0 or >180))
                    throw new InvalidDataException("Invalid 3D program node update.");
                prior.TryAdd(node.Name,state.Nodes.GetValueOrDefault(node.Name));
                Apply(node);
            }
            _=state.Poses();
        }
        catch
        {
            foreach (var (name,node) in prior)
                if (node==null) state.Nodes.Remove(name);
                else state.Nodes[name]=node;
            throw;
        }
        state.Changes++;
        document.ArtworkComments();
    }
}
