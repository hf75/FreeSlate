namespace FreeSlate;

/// <summary>Decoded geometry at the boundary with ECMA-363, ISO 14739 and other
/// artwork formats. Indices are local, zero based, with a stride of one, two
/// or three for points, lines or triangles. No file names are resolved.</summary>
public sealed record PdfArtworkMesh(IReadOnlyList<PdfPoint3> Positions, IReadOnlyList<int> Indices,
    PdfPoint3 Diffuse, double Opacity = 1, int Stride = 3)
{
    public IReadOnlyList<PdfPoint3> Colors { get; init; } = [];
    public IReadOnlyList<PdfPoint3> Normals { get; init; } = [];
    public IReadOnlyList<PdfPoint3> TexCoords { get; init; } = [];
    public PdfArtworkTexture? Texture { get; init; }
    public IReadOnlyList<PdfArtworkLayer> Layers { get; init; } = [];
    public IReadOnlyList<double> Alpha { get; init; } = [];
    public bool Lit { get; init; } = true;
    public PdfPoint3 Emissive { get; init; }
    public int Sides { get; init; } = 3;
    internal Func<double,double,PdfArtworkMesh>? Modifier { get; init; }
    internal (double First,double Last)? Range { get; init; }

    /// <summary>Evaluate skinning and subdivision in model space before the
    /// part's world transform. The stored geometry remains unchanged.</summary>
    public PdfArtworkMesh At(double time,double pixelsPerUnit=1)
    {
        if (!double.IsFinite(time) || !double.IsFinite(pixelsPerUnit) || pixelsPerUnit<=0)
            throw new ArgumentOutOfRangeException(nameof(time));
        return Modifier?.Invoke(time,pixelsPerUnit) ?? this;
    }
}

public sealed record PdfArtworkTexture(int Width,int Height,ReadOnlyMemory<byte> Rgba);
public sealed record PdfArtworkLayer(PdfArtworkTexture Texture,IReadOnlyList<PdfPoint3> Coordinates,
    int Operation,double Intensity,double? Constant,int Repeat,bool Alpha);
public sealed record PdfArtworkKey(double Time,PdfPoint3 Position,PdfPoint3 Scale,
    double Qx,double Qy,double Qz,double Qw);
public sealed record PdfArtworkPart(string Name,int? Parent,PdfMatrix3 Local,
    IReadOnlyList<PdfArtworkMesh> Meshes)
{
    /// <summary>Qualified node name used by 3D views, when different
    /// from the display name. PRC includes the owning product occurrence.
    /// A STEP decoder supplies the unique AP 242 UUID of every addressable
    /// part. Omitting it leaves that part unavailable to PDF node updates.</summary>
    public string? Identifier { get; init; }
    public bool? Visible { get; init; }
    public double? Opacity { get; init; }
    public PdfArtworkMode? Mode { get; init; }
    public bool IsCamera { get; init; }
    public IReadOnlyList<PdfArtworkKey> Frames { get; init; } = [];

    internal PdfMatrix3 At(double time)
    {
        if (Frames.Count == 0) return Local;
        int lo=0, hi=Frames.Count-1;
        while (lo+1<hi)
        {
            int mid=(lo+hi)>>1;
            if (time<Frames[mid].Time) hi=mid; else lo=mid;
        }
        var a=Frames[lo]; var b=Frames[hi];
        double t=lo==hi ? 0 : Math.Clamp((time-a.Time)/(b.Time-a.Time),0,1);
        var p=a.Position*(1-t)+b.Position*t;
        var s=a.Scale*(1-t)+b.Scale*t;
        // Interpolate unit rotations on the short arc. Opposite signs of
        // all four components describe the same rotation, even at a key.
        double dot=a.Qx*b.Qx+a.Qy*b.Qy+a.Qz*b.Qz+a.Qw*b.Qw;
        double alpha=Math.Acos(Math.Min(1,Math.Abs(dot))), r=Math.Sin(alpha);
        double u=r<1e-8 ? 1-t : Math.Sin((1-t)*alpha)/r;
        double v=(r<1e-8 ? t : Math.Sin(t*alpha)/r)*(dot<0 ? -1 : 1);
        double x=u*a.Qx+v*b.Qx, y=u*a.Qy+v*b.Qy, z=u*a.Qz+v*b.Qz, w=u*a.Qw+v*b.Qw;
        double k=2/(x*x+y*y+z*z+w*w);
        var m=new PdfMatrix3(
            new PdfPoint3(1-k*(y*y+z*z),k*(x*y+z*w),k*(x*z-y*w))*s.X,
            new PdfPoint3(k*(x*y-z*w),1-k*(x*x+z*z),k*(y*z+x*w))*s.Y,
            new PdfPoint3(k*(x*z+y*w),k*(y*z-x*w),1-k*(x*x+y*y))*s.Z,p);
        if (!m.Finite) throw new InvalidDataException("Invalid 3D keyframe.");
        return m;
    }
}

public sealed record PdfArtworkLight(PdfPoint3 Color, PdfPoint3 Direction)
{
    public PdfPoint3? Position { get; init; }
    public PdfPoint3 Attenuation { get; init; } = new(1,0,0);
    public double? SpotAngle { get; init; }
}

public sealed record PdfArtworkModel(IReadOnlyList<PdfArtworkPart> Parts)
{
    public PdfMatrix3? Camera { get; init; }
    public PdfProjection3? Projection { get; init; }
    public PdfPoint3 Ambient { get; init; }
    public IReadOnlyList<PdfArtworkLight> Lights { get; init; } = [];
    public IReadOnlyList<string> Warnings { get; init; } = [];

    internal void Validate()
    {
        if (Parts.Count>250000 || Lights.Count>256) throw new InvalidDataException("3D model size limit.");
        long left=30_000_000;
        for (int i=0;i<Parts.Count;i++)
        {
            var p=Parts[i];
            if (p.Parent is int parent && (uint)parent>=i || !p.Local.Finite ||
                (left-=p.Frames.Count+p.Name.Length+(p.Identifier?.Length??0))<0)
                throw new InvalidDataException("Invalid 3D node order or transform.");
            double last=double.NegativeInfinity;
            foreach (var k in p.Frames)
            {
                if (!double.IsFinite(k.Time) || k.Time<=last || !k.Position.Finite || !k.Scale.Finite)
                    throw new InvalidDataException("Invalid 3D key time or scale.");
                last=k.Time;
            }
            foreach (var mesh in p.Meshes)
            {
                int n=mesh.Positions.Count;
                if ((left-=1L+n+mesh.Indices.Count)<0 || mesh.Stride is <1 or >3 ||
                    mesh.Indices.Count%mesh.Stride!=0 || mesh.Indices.Any(x=>(uint)x>=n) ||
                    mesh.Positions.Any(v=>!v.Finite) || mesh.Colors.Count!=0 && mesh.Colors.Count!=n ||
                    mesh.Normals.Count!=0 && mesh.Normals.Count!=n ||
                    mesh.TexCoords.Count!=0 && (mesh.TexCoords.Count!=n || mesh.TexCoords.Any(v=>!v.Finite)) ||
                    mesh.Alpha.Count!=0 && mesh.Alpha.Count!=n || mesh.Layers.Count>8 ||
                    mesh.Layers.Any(t=>t.Coordinates.Count!=n || t.Coordinates.Any(v=>!v.Finite) || t.Texture.Width is <=0 or >32768 ||
                        t.Texture.Height is <=0 or >32768 || t.Texture.Width*(long)t.Texture.Height*4!=t.Texture.Rgba.Length) ||
                    mesh.Texture is { } tex && (tex.Width is <=0 or >32768 || tex.Height is <=0 or >32768 ||
                        tex.Width*(long)tex.Height*4!=tex.Rgba.Length))
                    throw new InvalidDataException("Invalid or oversized 3D mesh.");
            }
        }
    }

    internal (double First,double Last) Span()
    {
        double first=double.PositiveInfinity,last=double.NegativeInfinity;
        foreach (var p in Parts)
        {
            foreach (var m in p.Meshes)
                if (m.Range is { } span)
                {
                    first=Math.Min(first,span.First);
                    last=Math.Max(last,span.Last);
                }
            if (p.Frames.Count>0)
            {
                first=Math.Min(first,p.Frames[0].Time);
                last=Math.Max(last,p.Frames[^1].Time);
            }
        }
        return last<first ? (0,0) : (first,last);
    }
}

public sealed record PdfArtworkPose(PdfMatrix3 World,bool Visible,double? Opacity,PdfArtworkMode? Mode);

sealed partial class ArtworkInstance
{
    internal PdfArtworkModel? Model;
    internal readonly Dictionary<string,PdfArtworkNode> Nodes = new(StringComparer.Ordinal);
    internal readonly HashSet<PdfArtworkSession> Sessions = [];
    internal string Status="U";
    internal double Time,First,Last;
    internal long Changes;
    internal byte[]? Digest;

    internal PdfArtworkPose[] Poses(double? moment=null)
    {
        var parts=Model!.Parts;
        var poses=new PdfArtworkPose[parts.Count];
        for (int i=0;i<poses.Length;i++)
        {
            var p=parts[i];
            // Qualified identifiers distinguish repeated PRC occurrences and
            // STEP UUIDs. A display caption can identify a U3D node by name.
            PdfArtworkNode? state=null;
            if (p.Identifier!=null || StepNames==null) Nodes.TryGetValue(p.Identifier ?? p.Name,out state);
            var parent=p.Parent is int id ? poses[id] : null;
            var world=state?.Matrix ?? p.At(moment??Time);
            if (parent!=null) world=world.Then(parent.World);
            if (!world.Finite) throw new InvalidDataException("Invalid 3D world matrix.");
            poses[i]=new(world,state?.Visible ?? p.Visible ?? parent?.Visible ?? true,
                state?.Opacity ?? p.Opacity ?? parent?.Opacity,state?.Mode ?? p.Mode ?? parent?.Mode);
        }
        return poses;
    }

    internal void Reconcile(string inactive)
    {
        Status=Sessions.Any(s=>s.Active && (s.Playing || s.ScriptPlaying)) ? "L" : Sessions.Any(s=>s.Active) ? "I" :
            inactive=="L" && Last<=First && !Animated ? "I" : inactive;
        if (Status=="U")
        {
            Model=null;
            Nodes.Clear();
            Time=First=Last=0;
            Digest=null;
            StepNames=null;
            Changes++;
            ReleaseScript();
        }
    }
}
