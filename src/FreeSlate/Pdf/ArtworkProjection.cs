namespace FreeSlate;

public sealed partial class PdfArtworkSession
{
    PdfProjection3 requestedProjection=PdfProjection3.Default;
    PdfProjection3? fittedProjection;
    PdfMatrix3 fittedCamera;
    double fittedTime,fittedZoom;
    long fittedChanges;

    /// <summary>Effective projection in camera coordinates. For ANF, fit
    /// the clipping interval to the geometry of the current view and frame.
    /// Explicit XNF clipping is independent of model extents.</summary>
    public PdfProjection3 Projection
    {
        get
        {
            if (!Active || !requestedProjection.Automatic) return requestedProjection;
            if (fittedProjection==null || fittedChanges!=state.Changes || fittedTime!=state.Time ||
                fittedZoom!=zoom || fittedCamera!=Camera)
            {
                fittedProjection=FitClipping(requestedProjection);
                (fittedChanges,fittedTime,fittedZoom,fittedCamera)=(state.Changes,state.Time,zoom,Camera);
            }
            return fittedProjection;
        }
        private set { requestedProjection=value; fittedProjection=null; }
    }

    PdfProjection3 FitClipping(PdfProjection3 projection)
    {
        var inverse=Camera.Inverse();
        var poses=state.Poses();
        var parts=Model!.Parts;
        double low=double.PositiveInfinity,high=double.NegativeInfinity;
        double detail=zoom*projection.Magnification(Artwork.Box);
        void Include(double z)
        {
            if (!double.IsFinite(z)) throw new InvalidDataException("Invalid 3D clipping extent.");
            low=Math.Min(low,z);
            high=Math.Max(high,z);
        }
        for (int i=0;i<parts.Count;i++)
        {
            if (!poses[i].Visible) continue;
            var target=poses[i].World.Then(inverse);
            foreach (var mesh in parts[i].Meshes)
                foreach (var vertex in mesh.At(state.Time,detail).Positions)
                    Include(target.Point(vertex).Z);
        }
        if (Current!=null)
        {
            foreach (var cut in Current.Cuts) Include(inverse.Point(cut.Center).Z);
            foreach (var measure in Current.Measurements)
            {
                Include(inverse.Point(measure.Anchor).Z);
                Include(inverse.Point(measure.TextPosition).Z);
                // The plane normal and the text and leader axes are vectors.
                // Only positions influence the automatic clipping interval.
                foreach (var (key,p) in measure.Geometry)
                    if (key is "A2" or "A3" or "A4") Include(inverse.Point(p).Z);
            }
        }
        if (high<0) return projection;
        // Leave room for coplanar faces, lines and generated section geometry.
        // A face crossing the eye plane still needs a positive perspective
        // divisor. Scale that floor to the current model.
        double near=low>0 ? low*.5 : 0;
        if (projection.Perspective && near==0)
            near=Math.Max(1e-300,high*1e-12);
        double far=Math.Max(1e-299,high*2);
        return projection with { Near=near,Far=double.IsFinite(far)?far:null };
    }
}
