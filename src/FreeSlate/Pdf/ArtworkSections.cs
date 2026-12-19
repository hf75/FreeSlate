namespace FreeSlate;

public sealed partial class PdfArtworkSession
{
    long sectionVersion=long.MinValue;
    double sectionSize;

    /// <summary>Side length of a visible section plane, in world coordinates.
    /// Use the same animated extent throughout playback until node state changes.</summary>
    public double SectionPlaneSize => SectionExtent(default);

    internal double SectionExtent(CancellationToken token)
    {
        if (!Active || Current?.Cuts.Any(c=>c.Plane && c.Opacity>0)!=true) return 0;
        if (sectionVersion==state.Changes) return sectionSize;
        var parts=Model!.Parts;
        var moments=new HashSet<double> { state.First,state.Last };
        foreach (var part in parts)
        {
            token.ThrowIfCancellationRequested();
            PdfArtworkKey? previous=null;
            foreach (var key in part.Frames)
            {
                if (moments.Count>65536) throw new InvalidDataException("3D section keyframe limit.");
                moments.Add(key.Time);
                if (previous is { } p)
                {
                    // Translation extrema lie at the keys. Rotations can reach
                    // a larger extent between keys. Sample the short arc too.
                    double dot=Math.Abs(p.Qx*key.Qx+p.Qy*key.Qy+p.Qz*key.Qz+p.Qw*key.Qw);
                    int steps=(int)Math.Ceiling(32*Math.Acos(Math.Min(1,dot))/Math.PI);
                    for (int i=1;i<steps;i++) moments.Add(p.Time+(key.Time-p.Time)*i/steps);
                }
                previous=key;
            }
            foreach (var mesh in part.Meshes)
                if (mesh.Range is { } range)
                {
                    moments.Add(range.First);
                    moments.Add(range.Last);
                }
        }
        double x=double.PositiveInfinity,y=x,z=x,r=-x,t=-x,b=-x;
        long remaining=60_000_000;
        foreach (double moment in moments)
        {
            token.ThrowIfCancellationRequested();
            if ((remaining-=parts.Count)<0) throw new InvalidDataException("3D section extent limit.");
            var poses=state.Poses(moment);
            for (int i=0;i<parts.Count;i++)
                foreach (var mesh in parts[i].Meshes)
                {
                    var positions=mesh.At(moment).Positions;
                    if ((remaining-=positions.Count+1)<0) throw new InvalidDataException("3D section extent limit.");
                    foreach (var vertex in positions)
                    {
                        var point=poses[i].World.Point(vertex);
                        x=Math.Min(x,point.X); y=Math.Min(y,point.Y); z=Math.Min(z,point.Z);
                        r=Math.Max(r,point.X); t=Math.Max(t,point.Y); b=Math.Max(b,point.Z);
                    }
                }
        }
        double size=x>r ? 0 : new PdfPoint3(r-x,t-y,b-z).Length;
        if (!double.IsFinite(size)) throw new InvalidDataException("Invalid 3D section extent.");
        sectionVersion=state.Changes;
        return sectionSize=size;
    }
}
