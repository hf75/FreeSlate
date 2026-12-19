namespace FreeSlate;

// EC3 issue 156, Table 323a. Only RichMedia may carry a STEP model.
static class ArtworkFormats
{
    internal static bool StepMime(string label) => label is
        "model/step" or "model/step+xml" or "model/step+zip" or "model/step-xml+zip";

    internal static bool Step(string label) => label.ToUpperInvariant() is
        "STEP" or "STP" or "STEP-XML" or "STEP-ZIP" or "STEP-XML-ZIP" || StepMime(label.ToLowerInvariant());
}

/// <summary>13.6.5. X right, Y up. Camera Z increases into the scene.</summary>
public readonly record struct PdfPoint3(double X, double Y, double Z)
{
    internal static readonly PdfPoint3 Right = new(1,0,0), Up = new(0,1,0), Forward = new(0,0,1),
        White = new(1,1,1);
    internal bool Finite => double.IsFinite(X) && double.IsFinite(Y) && double.IsFinite(Z);
    internal double Length => Math.Sqrt(Dot(this));
    public static PdfPoint3 operator +(PdfPoint3 a, PdfPoint3 b) => new(a.X+b.X,a.Y+b.Y,a.Z+b.Z);
    public static PdfPoint3 operator -(PdfPoint3 a, PdfPoint3 b) => new(a.X-b.X,a.Y-b.Y,a.Z-b.Z);
    public static PdfPoint3 operator *(PdfPoint3 a, double s) => new(a.X*s,a.Y*s,a.Z*s);
    public double Dot(PdfPoint3 b) => X*b.X + Y*b.Y + Z*b.Z;
    public PdfPoint3 Cross(PdfPoint3 b) => new(Y*b.Z-Z*b.Y, Z*b.X-X*b.Z, X*b.Y-Y*b.X);
    internal PdfPoint3 Normal => Length is > 0 and < double.PositiveInfinity ? this * (1/Length) : default;
    internal PdfPoint3 Rgb => new(Math.Clamp(X,0,1),Math.Clamp(Y,0,1),Math.Clamp(Z,0,1));
    internal PdfPoint3 Times(PdfPoint3 b) => new(X*b.X,Y*b.Y,Z*b.Z);
}

/// <summary>Affine row-vector matrix. Rows are in PDF order. Translation
/// applies to positions and is deliberately absent from direction transforms.</summary>
public readonly record struct PdfMatrix3(PdfPoint3 X, PdfPoint3 Y, PdfPoint3 Z, PdfPoint3 Origin)
{
    public static readonly PdfMatrix3 Identity = new(PdfPoint3.Right,PdfPoint3.Up,PdfPoint3.Forward,default);
    public PdfPoint3 Vector(PdfPoint3 p) => X*p.X + Y*p.Y + Z*p.Z;
    public PdfPoint3 Point(PdfPoint3 p) => Vector(p)+Origin;
    public PdfMatrix3 Then(PdfMatrix3 next) => new(next.Vector(X),next.Vector(Y),next.Vector(Z),next.Point(Origin));
    internal bool Finite => X.Finite && Y.Finite && Z.Finite && Origin.Finite;
    public PdfMatrix3 Inverse()
    {
        var a = Y.Cross(Z);
        double k = 1/X.Dot(a);
        a *= k;
        var b = Z.Cross(X)*k;
        var c = X.Cross(Y)*k;
        PdfMatrix3 inv = new(new(a.X,b.X,c.X),new(a.Y,b.Y,c.Y),new(a.Z,b.Z,c.Z),default);
        inv = inv with { Origin = inv.Vector(Origin)*-1 };
        if (!inv.Finite || k == 0) throw new InvalidDataException("Singular 3D camera.");
        return inv;
    }

    internal static PdfMatrix3 Rotation(double x, double y, double z)
    {
        var (sx,cx) = Math.SinCos(x*Math.PI/180);
        var (sy,cy) = Math.SinCos(y*Math.PI/180);
        var (sz,cz) = Math.SinCos(z*Math.PI/180);
        return new PdfMatrix3(PdfPoint3.Right,new(0,cx,sx),new(0,-sx,cx),default)
            .Then(new(new(cy,0,-sy),PdfPoint3.Up,new(sy,0,cy),default))
            .Then(new(new(cz,sz,0),new(-sz,cz,0),PdfPoint3.Forward,default));
    }
}

public readonly record struct PdfArtworkBox(double Left,double Bottom,double Right,double Top)
{
    public double Width => Right-Left;
    public double Height => Top-Bottom;
    internal double X => Left+Width/2;
    internal double Y => Bottom+Height/2;
    internal bool Valid => Width>0 && Height>0 && double.IsFinite(Width+Height+Math.Abs(X)+Math.Abs(Y));
    internal bool Contains(double x,double y) => x>=Left && x<=Right && y>=Bottom && y<=Top;
}

public sealed record PdfProjection3(bool Perspective, bool Automatic, double Near, double? Far,
    double FieldOfView, double? Diameter, string Binding, double Scale)
{
    public static readonly PdfProjection3 Default = new(true,true,0,null,90,null,"W",1);
    internal double Magnification(PdfArtworkBox box)
    {
        double factor = Binding switch
        {
            "Min" => Math.Min(box.Width,box.Height), "Max" => Math.Max(box.Width,box.Height),
            "W" => box.Width, "H" => box.Height, _ => Perspective ? box.Width : 1
        };
        // At the limiting angles use the one-sided limits within a finite viewport.
        return Perspective ? (Diameter ?? factor)/(2*Math.Tan(Math.Clamp(FieldOfView,1e-10,180-1e-10)*Math.PI/360))
            : Scale*factor;
    }
}

public sealed record PdfArtworkCut(PdfPoint3 Center, PdfPoint3 Normal, bool Plane, double Opacity,
    PdfPoint3 Color, bool Intersection, PdfPoint3 Edge, bool Transparent, bool Cap)
{
    public double Distance(PdfPoint3 world) => Normal.Dot(world-Center);
}

public sealed record PdfArtworkMode(string Type, PdfPoint3 Auxiliary, PdfPoint3? Face,
    double Opacity, double Crease)
{
    public static readonly PdfArtworkMode Solid = new("Solid",default,null,.5,45);
    internal static bool Known(string mode) => mode is "Solid" or "SolidWireframe" or "Transparent"
        or "TransparentWireframe" or "BoundingBox" or "TransparentBoundingBox" or "TransparentBoundingBoxOutline"
        or "Wireframe" or "ShadedWireframe" or "HiddenWireframe" or "Vertices" or "ShadedVertices"
        or "Illustration" or "SolidOutline" or "ShadedIllustration";
}

public sealed record PdfArtworkNode(string Name, double? Opacity = null, bool? Visible = null,
    PdfMatrix3? Matrix = null, PdfArtworkMode? Mode = null, int? Instance = null)
{
    internal Pdf.Dict? Source { get; init; }
}

public sealed record PdfArtworkUnits(double Numerator, double Denominator, string Label)
{
    public double Display(double model) => model*(Numerator/Denominator);
}

public sealed record PdfArtworkMeasurement(int? ObjectNumber, string Subtype, string Title,
    PdfPoint3 Anchor, PdfPoint3 TextPosition, double TextSize, PdfPoint3 Color, string Label)
{
    public IReadOnlyDictionary<string,PdfPoint3> Geometry { get; init; } =
        new Dictionary<string,PdfPoint3>().AsReadOnly();
    public string? FirstNode { get; init; }
    public string? SecondNode { get; init; }
    public int? CommentObject { get; init; }
    public string? Comment { get; init; }
    public int? Columns { get; init; }
    public int? Rows { get; init; }
    public double Extension { get; init; }
    public bool ShowArc { get; init; }
    public bool Radius { get; init; } = true;
    /// <summary>Full dimension label. The stored value already represents
    /// the specified radius or diameter and does not need rescaling.</summary>
    public string DisplayLabel => Subtype=="RD3" ? (Radius ? "R" : "⌀")+Label : Label;
    public bool Degrees { get; init; }
    public double? Value { get; init; }
    public string Units { get; init; } = "";
    public string Suffix { get; init; } = "";
    public int Precision { get; init; }
}

public sealed record PdfArtworkView(int? ObjectNumber, string Name, string InternalName,
    PdfMatrix3? Camera, IReadOnlyList<string> Path, double? Orbit, PdfProjection3 Projection,
    PdfPoint3 Background, bool Entire, PdfArtworkMode? Mode, string Lights,
    IReadOnlyList<PdfArtworkCut> Cuts, bool Reset, IReadOnlyList<PdfArtworkNode> Nodes,
    IReadOnlyList<PdfArtworkMeasurement> Measurements, bool Overlay)
{
    internal Pdf.Dict? Source { get; init; }
}

public sealed record PdfArtworkComment(int Page, int Index, string Text, int View, int? ObjectNumber)
{
    internal byte[]? Checksum { get; init; }
}

public sealed record PdfArtwork(int MediaIndex, int AssetIndex, string Format, int? Reference,
    PdfArtworkBox Rectangle, PdfArtworkBox Box, bool Interactive, string Activation, string Deactivation,
    string OnActivate, string OnDeactivate, PdfRichPresentation Presentation, PdfMediaAnimation Animation,
    PdfArtworkUnits Units, int? DefaultView, int? InitialView, int Presets, IReadOnlyList<PdfArtworkView> Views,
    IReadOnlyList<PdfArtworkComment> Comments)
{
    internal Pdf.Dict? Shared { get; init; }
    internal Pdf.Dict? RichSource { get; init; }
    internal Pdf.Dict? Stream { get; init; }
    public bool HasScript { get; init; }
    public string ColorSpace { get; init; } = "DeviceRGB";
    public IReadOnlyList<string> ResourceNames { get; init; } = [];
    public IReadOnlyList<PdfArtworkResource> Resources { get; init; } = [];
}
