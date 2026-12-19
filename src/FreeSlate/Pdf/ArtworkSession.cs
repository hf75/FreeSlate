using System.Security.Cryptography;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    readonly HashSet<PdfArtworkSession> artworkSessions = [];
    readonly Dictionary<Dict,ArtworkInstance> sharedArtwork = [];

    /// <summary>Open an inactive 3D annotation. A caller can supply a decoder
    /// for other revisions of an external model format. It receives only local
    /// stream bytes and is called only upon activation.</summary>
    public PdfArtworkSession OpenArtwork(int index, bool allowPageActivation = false,
        Func<string,ReadOnlyMemory<byte>,PdfArtworkModel?>? decoder = null,
        int? configuration = null,int? instance = null)
    {
        CheckExtraction();
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (artworkSessions.Count>=1024) throw new InvalidOperationException("3D session count limit.");
        var art=Artwork(index,configuration,instance);
        var key=art.Shared ?? MediaOwner(index);
        if (!sharedArtwork.TryGetValue(key,out var state))
        {
            state=new();
            // Configurations of a RichMedia annotation may have unrelated assets.
            if (Media[index].Type=="3D") sharedArtwork.Add(key,state);
        }
        var session=new PdfArtworkSession(this,art,state,allowPageActivation,decoder);
        state.Sessions.Add(session);
        artworkSessions.Add(session);
        return session;
    }

    internal void ForgetArtwork(PdfArtworkSession session,ArtworkInstance instance)
    {
        if (session.StaticOutput)
        {
            outputArtwork!.Remove(session);
            instance.Sessions.Remove(session);
            instance.Reconcile("U");
            return;
        }
        artworkSessions.Remove(session);
        instance.Sessions.Remove(session);
        if (instance.Sessions.Count==0)
        {
            instance.Reconcile("U");
            sharedArtwork.Remove(session.Artwork.Shared ?? mediaOwners[session.Artwork.MediaIndex]);
        }
        else instance.Reconcile(instance.Status);
        ArtworkComments();
    }

    internal void ArtworkComments()
    {
        file.StaticArtworkOutput=outputArtwork!=null;
        file.Active3DComments.Clear();
        file.ActiveProjections.Clear();
        file.ActiveArtwork.Clear();
        foreach (var active in outputArtwork ?? artworkSessions)
        {
            if (!active.Active) continue;
            var item=media![active.Artwork.MediaIndex];
            file.ActiveArtwork[(item.Page,item.AnnotationIndex)]=active;
            foreach (var comment in active.Comments)
                file.Active3DComments.Add((comment.Page,comment.Index));
            if (active.Current?.Measurements.Any(m=>m.CommentObject!=null)==true)
                foreach (var measure in active.Measurements)
                    if (measure.CommentObject is int id) file.ActiveProjections.Add(id);
        }
    }

    internal void ChangedArtwork() => file.Warnings.Add("3D artwork has changed since its view comment was created.");

    /// <summary>Apply a GoTo3DView request authorised by IPdfActionHost.Allow.
    /// The annotation and view identities must belong to this document.</summary>
    public bool ApplyArtworkCommand(PdfActionRequest request,PdfArtworkSession target)
    {
        if (!artworkSessions.Contains(target) || request.Action.Type!="GoTo3DView" ||
            request.Media is not { Source:{ } d } command || command.DocumentIdentity!=file ||
            file.Dictionary(d.Get("TA"))!=MediaOwner(target.Artwork.MediaIndex)) return false;
        var art=target.Artwork;
        int n=art.Presets;
        object? value=file.Resolve(d.Get("V"));
        if (value is Dict standalone && (standalone.Stream!=null ||
            file.Resolve(standalone.Get("Type")) is not (null or "3DView") ||
            file.Resolve(standalone.Get("XN")) is not byte[])) return false;
        int previous=target.View is int preset && preset<n ? preset : -1;
        int? choice=value switch
        {
            "D" => art.DefaultView ?? -1, "F" when n>0 => 0, "L" when n>0 => n-1,
            "N" or "P" when previous<0 => art.DefaultView ?? -1,
            "N" => (previous+1)%n,
            "P" => (previous+n-1)%n,
            double i when i<n && file.IntegerValue(value) => (int)i,
            byte[] name => ByName(file.Text(name)),
            Dict view => Enumerable.Range(0,art.Views.Count).Cast<int?>()
                .FirstOrDefault(i=>art.Views[i!.Value].Source==view),
            _ => null
        };
        int? ByName(string label)
        {
            for (int i=0;i<n;i++) if (art.Views[i].InternalName==label) return i;
            return null;
        }
        PdfArtworkView? direct=null;
        if (choice==null)
        {
            if (value is not Dict view) return false;
            direct=new ArtworkReader(this,art.MediaIndex,art.RichSource).View(view);
        }
        if (!target.Active) target.Activate();
        if (direct!=null) target.ApplyView(null,direct);
        else target.SelectView(choice<0 ? null : choice);
        return true;
    }
}

public readonly record struct PdfProjected(double X,double Y,double Z,bool Visible,bool Ghost);

/// <summary>Camera and view selection are local. Geometry, keyframe time and
/// runtime node overrides are shared only through a common 3DRef.</summary>
public sealed partial class PdfArtworkSession : IDisposable
{
    readonly PdfDocument document;
    readonly ArtworkInstance state;
    readonly bool allowPageActivation;
    readonly Func<string,ReadOnlyMemory<byte>,PdfArtworkModel?>? decoder;
    bool closed,wasCurrent,wasVisible,manual;
    long selectedAt;
    double zoom=1,orbit=1;
    public PdfArtwork Artwork { get; }
    internal bool StaticOutput { get; init; }
    public bool Active { get; private set; }
    public bool Playing { get; private set; }
    public int? View { get; private set; }
    public string Status => state.Status;
    public double Time => state.Time;
    public double Zoom => zoom;
    public PdfArtworkModel? Model => Active ? state.Model : null;
    public PdfArtworkView? Current { get; private set; }
    public PdfMatrix3 Camera { get; private set; } = PdfMatrix3.Identity;
    public bool AtPreset => Active && Current!=null && !manual && selectedAt==state.Changes;
    public bool OverlayVisible => AtPreset && Current!.Overlay;
    public PageScene? Overlay() => OverlayVisible ? document.ArtworkOverlay(Artwork,Current!) : null;
    public IReadOnlyList<PdfArtworkComment> Comments => AtPreset ?
        Array.AsReadOnly(Artwork.Comments.Where(c=>c.View==View ||
            Artwork.Views[c.View].Source is { } view && view==Current!.Source).ToArray()) : [];
    public IReadOnlyList<int> ChangedComments { get; private set; } = [];
    public IReadOnlyDictionary<string,PdfArtworkNode> Nodes => state.Nodes.AsReadOnly();

    internal PdfArtworkSession(PdfDocument document,PdfArtwork artwork,ArtworkInstance state,
        bool allowPageActivation, Func<string,ReadOnlyMemory<byte>,PdfArtworkModel?>? decoder)
    {
        (this.document,Artwork,this.state,this.allowPageActivation,this.decoder)=
            (document,artwork,state,allowPageActivation,decoder);
        View=artwork.InitialView;
        Current=View is int i ? artwork.Views[i] : null;
    }

    void EnsureActive()
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        if (!Active) throw new InvalidOperationException("Inactive 3D annotation.");
    }

    /// <summary>Try to load the model for an authorized activation event.
    /// Unknown model formats and unreadable geometry keep the annotation
    /// inactive, so the page can continue to show its normal appearance.</summary>
    public bool TryActivate()
    {
        try { Activate(); return true; }
        catch (Exception ex) when (ex is NotSupportedException or InvalidDataException) { return false; }
    }

    public void Activate()
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        if (Active) return;
        if (Artwork.RichSource==null && ArtworkFormats.Step(Artwork.Format))
            throw new NotSupportedException("STEP is restricted to RichMedia.");
        var old=Status;
        bool creating=state.Model==null;
        if (creating)
        {
            var bytes=document.ReadMediaAsset(Artwork.MediaIndex,Artwork.AssetIndex);
            var model=decoder?.Invoke(Artwork.Format,bytes) ?? ArtworkDecoder.Read(Artwork.Format,bytes);
            model.Validate();
            if (ArtworkFormats.Step(Artwork.Format)) state.IndexStep(Artwork,model);
            (state.First,state.Last)=model.Span();
            state.Time=state.First;
            // 13.6.6 prescribes MD5 solely to detect stale comments.
            state.Digest=MD5.HashData(bytes);
            state.Model=model;
        }
        ChangedComments=Array.AsReadOnly(Enumerable.Range(0,Artwork.Comments.Count)
            .Where(i=>Artwork.Comments[i].Checksum is { } hash && !hash.AsSpan().SequenceEqual(state.Digest)).ToArray());
        if (ChangedComments.Count>0) document.ChangedArtwork();
        Active=true;
        try
        {
            SelectView(Artwork.InitialView);
            if (creating) InitializeScript();
            Playing=Artwork.OnActivate=="L" && CanPlay;
            ScriptPlaying=Artwork.OnActivate=="L" && CanRunScript;
            state.Reconcile("I");
        }
        catch
        {
            Active=Playing=ScriptPlaying=false;
            state.Reconcile(old);
            document.ArtworkComments();
            throw;
        }
    }

    public void Deactivate()
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        if (!Active) return;
        Active=Playing=ScriptPlaying=false;
        state.Reconcile(Artwork.OnDeactivate is "I" or "L" ? Artwork.OnDeactivate : "U");
        document.ArtworkComments();
    }

    public void NotifyPage(bool current,bool visible)
    {
        ObjectDisposedException.ThrowIf(closed,this);
        CheckCallback();
        if (allowPageActivation && !Active &&
            (Artwork.Activation=="PO" && current && !wasCurrent || Artwork.Activation=="PV" && visible && !wasVisible))
            TryActivate();
        if (Active && (Artwork.Deactivation=="PC" && wasCurrent && !current ||
                       Artwork.Deactivation=="PI" && wasVisible && !visible))
            Deactivate();
        (wasCurrent,wasVisible)=(current,visible);
    }

    public bool CanPlay => Active && state.Last>state.First && Artwork.Animation.PlayCount!=0 &&
        Artwork.Animation.Style is "Linear" or "Oscillating";

    public void Play(bool play=true)
    {
        EnsureActive();
        Playing=play && CanPlay;
        ScriptPlaying=play && CanRunScript;
        state.Reconcile("I");
    }

    /// <summary>Advance the shared timeline using elapsed time since Play.
    /// A finite animation becomes instantiated at the terminal frame.</summary>
    public void Tick(double elapsed)
    {
        EnsureActive();
        if (ScriptPlaying) TickScript(elapsed);
        if (!Playing) return;
        var a=Artwork.Animation;
        state.Time=a.TimeAt(elapsed,state.First,state.Last);
        if (a.PlayCount>0 && elapsed*a.Speed>=a.PlayCount*
            (a.Style=="Oscillating" ? 2*Math.PI : state.Last-state.First))
        {
            Playing=false;
            state.Reconcile("I");
        }
    }

    public IReadOnlyList<PdfArtworkPose> Poses()
    {
        EnsureActive();
        return Array.AsReadOnly(state.Poses());
    }

    public void SetNode(PdfArtworkNode node)
    {
        EnsureActive();
        if (node.Matrix is { Finite:false } || node.Opacity is double a && (!double.IsFinite(a) || a<0 || a>1))
            throw new ArgumentOutOfRangeException(nameof(node));
        Apply(node);
        state.Changes++;
        document.ArtworkComments();
    }

    void Apply(PdfArtworkNode node)
    {
        if (state.StepNames!=null) node=node with { Name=state.NodeKey(node.Name) };
        if (!state.Nodes.TryGetValue(node.Name,out var old))
        {
            if (state.Nodes.Count>=250000) throw new InvalidDataException("3D node override limit.");
            state.Nodes[node.Name]=node;
        }
        else state.Nodes[node.Name]=node with
        {
            Opacity=node.Opacity ?? old.Opacity, Visible=node.Visible ?? old.Visible,
            Matrix=node.Matrix ?? old.Matrix, Mode=node.Mode ?? old.Mode,
            Instance=node.Source==null ? old.Instance : node.Instance, Source=node.Source ?? old.Source
        };
    }

    public void SelectView(int? index) => ApplyView(index,index is int i ? Artwork.Views[i] : null);

    internal void ApplyView(int? index,PdfArtworkView? view)
    {
        EnsureActive();
        var model=Model!;
        var saved=state.Nodes.ToArray();
        try
        {
            if (view?.Reset==true) state.Nodes.Clear();
            if (view!=null) foreach (var node in view.Nodes) Apply(node);
            var poses=state.Poses();
            var camera=view?.Camera ?? model.Camera;
            if (view?.Path is { Count:>0 } path)
            {
                if (Artwork.Format!="U3D") throw new InvalidDataException("U3D view path in another 3D format.");
                int? parent=null;
                for (int k=0;k<path.Count;k++)
                {
                    int id=-1;
                    for (int j=0;j<model.Parts.Count;j++)
                        if (model.Parts[j].Parent==parent && model.Parts[j].Name==path[k]) { id=j; break; }
                    if (id<0) throw new InvalidDataException("Unknown U3D view node.");
                    parent=id;
                }
                if (parent is not int p || !model.Parts[p].IsCamera) throw new InvalidDataException("Expected a U3D view.");
                camera=poses[p].World;
            }
            var projection=view?.Projection ?? model.Projection ?? PdfProjection3.Default;
            var (center,diameter)=Extent(model,poses);
            if (camera==null)
            {
                double d=diameter*.6;
                if (projection.Perspective)
                    d+=diameter*projection.Magnification(Artwork.Box)/Math.Min(Artwork.Box.Width,Artwork.Box.Height);
                camera=PdfMatrix3.Identity with { Origin=center-PdfPoint3.Forward*d };
            }
            double distance=camera.Value.Inverse().Point(center).Z;
            orbit=view?.Orbit ?? (distance>0 ? distance : diameter);
            Camera=camera.Value;
            Projection=projection;
        }
        catch
        {
            state.Nodes.Clear();
            foreach (var pair in saved) state.Nodes.Add(pair.Key,pair.Value);
            throw;
        }
        if (view?.Reset==true || view?.Nodes.Count>0) state.Changes++;
        selectedAt=state.Changes;
        View=index;
        Current=view;
        manual=false;
        zoom=1;
        document.ArtworkComments();
    }

    static (PdfPoint3 Center,double Diameter) Extent(PdfArtworkModel model,PdfArtworkPose[] poses)
    {
        double x=double.PositiveInfinity,y=x,z=x,r=-x,t=-x,b=-x;
        for (int i=0;i<poses.Length;i++)
            foreach (var grid in model.Parts[i].Meshes)
                foreach (var local in grid.Positions)
                {
                    var p=poses[i].World.Point(local);
                    x=Math.Min(x,p.X); y=Math.Min(y,p.Y); z=Math.Min(z,p.Z);
                    r=Math.Max(r,p.X); t=Math.Max(t,p.Y); b=Math.Max(b,p.Z);
                }
        if (x>r) return (default,1);
        var delta=new PdfPoint3(r-x,t-y,b-z);
        if (!double.IsFinite(delta.Length)) throw new InvalidDataException("3D model extent.");
        return (new PdfPoint3(x,y,z)+delta*.5,delta.Length>0 ? delta.Length : 1);
    }

    /// <summary>Orbit around the camera's CO point, pan in camera coordinates,
    /// and multiply magnification. Returning to the same numerical transform
    /// does not restore overlays. SelectView is required to do that.</summary>
    public void Navigate(double yaw=0,double pitch=0,double roll=0,double panX=0,double panY=0,double scale=1)
    {
        EnsureActive();
        if (!Artwork.Interactive) throw new InvalidOperationException("Noninteractive 3D annotation.");
        if (!double.IsFinite(yaw+pitch+roll+panX+panY+scale) || scale<=0)
            throw new ArgumentOutOfRangeException(nameof(scale));
        var pivot=PdfPoint3.Forward*orbit;
        var rotation=PdfMatrix3.Rotation(pitch%360,yaw%360,roll%360);
        var delta=rotation with { Origin=pivot-rotation.Vector(pivot)+new PdfPoint3(panX,panY,0) };
        var camera=delta.Then(Camera);
        _=camera.Inverse();
        Camera=camera;
        zoom=Math.Clamp(zoom*scale,1e-6,1e6);
        manual=true;
        document.ArtworkComments();
    }

    internal double Magnification => Projection.Magnification(Artwork.Box)*zoom;
    internal double Near => Projection.Perspective && Projection.Near<=0 ? 1e-12 : Projection.Near;

    /// <summary>Project a world-space point to default page coordinates, before
    /// page rotation. Explicit clipping and the view box apply to the result.</summary>
    public PdfProjected Project(PdfPoint3 world)
    {
        EnsureActive();
        if (!world.Finite) throw new ArgumentOutOfRangeException(nameof(world));
        return Map(world,Camera.Inverse().Point(world));
    }

    internal PdfProjected Map(PdfPoint3 world,PdfPoint3 p)
    {
        bool visible=p.Z>=Near && !(p.Z>Projection.Far),ghost=false;
        if (Current!=null)
            foreach (var cut in Current.Cuts)
                if (cut.Distance(world)>0)
                {
                    if (cut.Transparent) ghost=true;
                    else visible=false;
                }
        var box=Artwork.Box;
        double scale=Projection.Perspective ? Magnification/Math.Max(p.Z,Near) : Magnification;
        double x=box.X+p.X*scale,y=box.Y+p.Y*scale;
        return new(Artwork.Rectangle.X+x,Artwork.Rectangle.Y+y,p.Z,visible && box.Contains(x,y),ghost);
    }

    public IReadOnlyList<PdfArtworkMeasurement> Measurements
    {
        get
        {
            if (!Active || Current is not { Measurements.Count:>0 } view) return [];
            var visible=new HashSet<string>();
            var poses=state.Poses();
            for (int i=0;i<poses.Length;i++)
                if (poses[i].Visible)
                {
                    var part=Model!.Parts[i];
                    if (part.Identifier!=null || state.StepNames==null) visible.Add(part.Identifier ?? part.Name);
                }
            return Array.AsReadOnly(view.Measurements.Where(m=>
                state.NodeVisible(m.FirstNode,visible) && state.NodeVisible(m.SecondNode,visible)).ToArray());
        }
    }

    public void Dispose()
    {
        if (closed) return;
        CheckCallback();
        closed=true;
        Active=Playing=ScriptPlaying=false;
        document.ForgetArtwork(this,state);
    }
}
