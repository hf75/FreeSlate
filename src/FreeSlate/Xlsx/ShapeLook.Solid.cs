using System.Xml.Linq;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>How the edge of a face is cut off (ECMA-376 Part 1, 20.1.10.9), in the order of MsoBevelType.</summary>
public enum BevelKind
{
    RelaxedInset,
    Circle,
    Slope,
    Cross,
    Angle,
    SoftRound,
    Convex,
    CoolSlant,
    Divot,
    Riblet,
    HardEdge,
    ArtDeco,
}

/// <summary>What something in space seems to be made of (ECMA-376 Part 1, 20.1.10.50), in the order of MsoPresetMaterial: the old ones are those of Office 97.</summary>
public enum SolidMaterial
{
    OldMatte,
    OldPlastic,
    OldMetal,
    Wireframe,
    Matte,
    Plastic,
    Metal,
    /// <summary>What is used where nothing else is said.</summary>
    WarmMatte,
    TranslucentPowder,
    Powder,
    DarkEdge,
    SoftEdge,
    Clear,
    Flat,
    SoftMetal,
}

/// <summary>The edge cut off a face: how, how far into the face and how deep, in points.</summary>
public sealed record ShapeBevel(BevelKind Kind = BevelKind.Circle, double Width = 6, double Height = 6);

/// <summary>How an object stands in space (ECMA-376 Part 1, 20.1.5): its depth, bevels and outline, what it is made of, how it is turned, and the camera and the light it is seen in. Lengths in points, angles in degrees.</summary>
public sealed record ShapeSolid
{
    /// <summary>How deep it is; 0 for a flat one.</summary>
    public double Depth { get; init; }

    /// <summary>The color of its depth; null for that of its line or its fill.</summary>
    public StyleColor? DepthColor { get; init; }

    /// <summary>How wide the outline of the whole body is; 0 for none.</summary>
    public double Contour { get; init; }

    /// <summary>The color of this outline; null for that of its line.</summary>
    public StyleColor? ContourColor { get; init; }

    /// <summary>The edge cut off the face in front; null for none.</summary>
    public ShapeBevel? Top { get; init; }

    /// <summary>The edge cut off the face behind; null for none.</summary>
    public ShapeBevel? Bottom { get; init; }

    public SolidMaterial Material { get; init; } = SolidMaterial.WarmMatte;

    /// <summary>
    /// How it is turned around the upright line, around the level one and in the plane, from 0 to 360 as the pane of PowerPoint shows them (X, Y and Z rotation); null for as the camera has it.
    /// </summary>
    public (double X, double Y, double Z)? Turn { get; init; }

    /// <summary>The camera by the name files give it (ECMA-376 Part 1, 20.1.10.47): orthographicFront, isometricTopUp, obliqueTopRight, perspectiveRelaxed and so on.</summary>
    public string Camera { get; init; } = "orthographicFront";

    /// <summary>The angle a camera in perspective sees; null for its own.</summary>
    public double? FieldOfView { get; init; }

    /// <summary>The light by the name files give it (ECMA-376 Part 1, 20.1.10.30): threePt, balanced, soft, harsh, flood, contrasting, morning, sunrise, sunset, chilly, freezing, flat, twoPt, glow, brightRoom.</summary>
    public string Light { get; init; } = "threePt";

    /// <summary>How far the light is turned.</summary>
    public double LightAngle { get; init; }

    /// <summary>How far it stands above the ground.</summary>
    public double Above { get; init; }

    static readonly XNamespace A = Dml.A;

    /// <summary>What something says of its place in space; null for a flat one.</summary>
    internal static ShapeSolid? Read(XElement? properties)
    {
        var (scene, body) = (properties?.Element(A + "scene3d"), properties?.Element(A + "sp3d"));
        var (camera, light) = (scene?.Element(A + "camera"), scene?.Element(A + "lightRig"));
        static ShapeBevel? Bevel(XElement? bevel) => bevel == null ? null
            : new ShapeBevel(Array.IndexOf(DepthFormat.BevelNames, (string?)bevel.Attribute("prst") ?? "circle") is > 0 and var at ? (BevelKind)(at - 1) : BevelKind.Circle, Dml.Number(bevel, "w", 76200) / 12700, Dml.Number(bevel, "h", 76200) / 12700);
        StyleColor? Color(string name) => Dml.Color(body?.Element(A + name)) is { } color ? ShapeColors.Read(new XElement("color", color)) : null;
        double Length(string name) => Dml.Number(body, name, 0) / 12700;
        static double Angle(XElement turn, string name) => Dml.Number(turn, name, 0) / 60000;
        var solid = new ShapeSolid
        {
            Depth = Length("extrusionH"), DepthColor = Color("extrusionClr"), Contour = Length("contourW"), ContourColor = Color("contourClr"), Above = Length("z"),
            Top = Bevel(body?.Element(A + "bevelT")), Bottom = Bevel(body?.Element(A + "bevelB")),
            Material = Array.IndexOf(DepthFormat.MaterialNames, (string?)body?.Attribute("prstMaterial")) is >= 0 and var material ? (SolidMaterial)material : SolidMaterial.WarmMatte,
            Camera = (string?)camera?.Attribute("prst") ?? "orthographicFront", FieldOfView = camera?.Attribute("fov") != null ? Dml.Number(camera, "fov", 0) / 60000 : null,
            Turn = camera?.Element(A + "rot") is { } turn ? (Angle(turn, "lon"), Angle(turn, "lat"), Angle(turn, "rev")) : null,
            Light = (string?)light?.Attribute("rig") ?? "threePt", LightAngle = light?.Element(A + "rot") is { } lit ? Angle(lit, "rev") : 0,
        };
        return solid == new ShapeSolid() ? null : solid;
    }

    /// <summary>Writes how something stands in space in the place of what it said, as the panes of Office write it; null makes it flat.</summary>
    /// <param name="styled">Whether its style has it stand in space where it says nothing.</param>
    internal static void Write(XElement properties, ShapeSolid? solid, bool styled, string[] order)
    {
        static double Checked(double value, double to, string what) => value >= 0 && value <= to ? value : throw new ArgumentOutOfRangeException(nameof(solid), value, what);
        // 1584 points, 22 inches, is as far as the panes of Office go.
        static XAttribute? Length(string name, double points) => Checked(points, 1584, "A body in space is 0 to 1584 points deep, wide and high.") > 0 ? new XAttribute(name, Dml.Text(points * 12700)) : null;
        static string Angle(double degrees) => double.IsFinite(degrees) ? Dml.Text((degrees % 360 + 360) % 360 * 60000) : throw new ArgumentOutOfRangeException(nameof(solid), degrees, "An angle is a number of degrees.");
        static XElement? Bevel(string name, ShapeBevel? bevel) => bevel == null ? null : !Enum.IsDefined(bevel.Kind) ? throw new ArgumentOutOfRangeException(nameof(solid), bevel.Kind, "There is no such bevel.")
            : new XElement(A + name, new XAttribute("w", Dml.Text(Checked(bevel.Width, 1584, "A bevel is 0 to 1584 points wide.") * 12700)), new XAttribute("h", Dml.Text(Checked(bevel.Height, 1584, "A bevel is 0 to 1584 points high.") * 12700)),
                bevel.Kind == BevelKind.Circle ? null : new XAttribute("prst", DepthFormat.BevelNames[(int)bevel.Kind + 1]));
        XElement? scene = null, body = null;
        if (solid is not null || styled)
        {
            var said = solid ?? new ShapeSolid();
            if (!DepthFormat.CameraNames.Contains(said.Camera))
                throw new ArgumentException($"No camera is called '{said.Camera}'.", nameof(solid));
            if (!DepthFormat.LightNames.Contains(said.Light))
                throw new ArgumentException($"No light is called '{said.Light}'.", nameof(solid));
            if (!Enum.IsDefined(said.Material))
                throw new ArgumentOutOfRangeException(nameof(solid), said.Material, "There is no such material.");
            if (said.FieldOfView is { } seen && !said.Camera.Contains("erspective", StringComparison.Ordinal))
                throw new ArgumentException("Only a camera that sees in perspective has a field of view.", nameof(solid));
            scene = new XElement(A + "scene3d",
                new XElement(A + "camera", new XAttribute("prst", said.Camera), said.FieldOfView is { } angle ? new XAttribute("fov", Dml.Text(Checked(angle, 180, "A camera sees 0 to 180 degrees.") * 60000)) : null,
                    said.Turn is var (x, y, z) ? new XElement(A + "rot", new XAttribute("lat", Angle(y)), new XAttribute("lon", Angle(x)), new XAttribute("rev", Angle(z))) : null),
                new XElement(A + "lightRig", new XAttribute("rig", said.Light), new XAttribute("dir", "t"),
                    said.LightAngle != 0 ? new XElement(A + "rot", new XAttribute("lat", 0), new XAttribute("lon", 0), new XAttribute("rev", Angle(said.LightAngle))) : null));
            body = new XElement(A + "sp3d", double.IsFinite(said.Above) && Math.Abs(said.Above) <= 4000 ? said.Above != 0 ? new XAttribute("z", Dml.Text(said.Above * 12700)) : null
                    : throw new ArgumentOutOfRangeException(nameof(solid), said.Above, "A body stands up to 4000 points above the ground."),
                Length("extrusionH", said.Depth), Length("contourW", said.Contour), said.Material == SolidMaterial.WarmMatte ? null : new XAttribute("prstMaterial", DepthFormat.MaterialNames[(int)said.Material]),
                Bevel("bevelT", said.Top), Bevel("bevelB", said.Bottom), said.DepthColor is { } deep ? new XElement(A + "extrusionClr", ShapeColors.Color(deep)) : null,
                said.ContourColor is { } round ? new XElement(A + "contourClr", ShapeColors.Color(round)) : null);
        }
        properties.Elements().Where(e => e.Name.Namespace == A && e.Name.LocalName is "scene3d" or "sp3d" or "flatTx" && e.Name.Namespace == A).Remove();
        if (scene != null)
            Dml.Put(properties, scene, order);
        if (body != null && (body.HasAttributes || body.HasElements || styled))
            Dml.Put(properties, body, order);
    }
}

// Objects in space (catalog: effects.bevel, effects.extrusion, effects.camera).
public sealed partial class ShapeLook
{
    /// <summary>What the style has the object be in space.</summary>
    XElement? StyledSolid => Home == null || pieces == Dml.LetterOrder ? null : Place.StyledSolid;

    /// <summary>How the object stands in space, of its own or of its style: its depth, bevels, turns, camera and light; null for a flat one, and to make it one.</summary>
    /// <exception cref="InvalidOperationException">It is some letters: these stand in space with all of their text (TextRoom.Solid).</exception>
    public ShapeSolid? Solid
    {
        get => Properties is { } said && (said.Element(A + "scene3d") != null || said.Element(A + "sp3d") != null) ? ShapeSolid.Read(said) : ShapeSolid.Read(StyledSolid);
        set
        {
            if (pieces == Dml.LetterOrder)
                throw new InvalidOperationException("Letters stand in space with all of their text.");
            change(() => ShapeSolid.Write(Made, value, StyledSolid != null, pieces));
        }
    }
}
