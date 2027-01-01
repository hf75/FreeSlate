using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>Depth, bevels, camera and light of something drawn (ECMA-376 Part 1, 20.1.5). What was measured of Excel stands in questions/vba/vbaexcel3/03-effects.</summary>
sealed class DepthFormat(FormatPlace place)
{
    static readonly XNamespace A = Dml.A;

    // The extensions that keep what is not seen, as Excel writes them.
    const string HiddenScene = "{31F19639-BCED-4A60-ADC4-E9642A236FB7}", HiddenBody = "{E45631CC-5BF2-4C18-A39C-3461C7D3F71A}";

    /// <summary>The cameras by their numbers for macros (MsoPresetCamera), from 1 on, with the turns to the right, up and around Excel tells of them, in degrees.</summary>
    static readonly string[] Cameras =
    [
        "legacyObliqueTopLeft 0 0 0", "legacyObliqueTop 0 0 0", "legacyObliqueTopRight 0 0 0", "legacyObliqueLeft 0 0 0", "legacyObliqueFront 0 0 0", "legacyObliqueRight 0 0 0",
        "legacyObliqueBottomLeft 0 0 0", "legacyObliqueBottom 0 0 0", "legacyObliqueBottomRight 0 0 0", "legacyPerspectiveTopLeft 0 0 0", "legacyPerspectiveTop 0 0 0",
        "legacyPerspectiveTopRight 0 0 0", "legacyPerspectiveLeft 0 0 0", "legacyPerspectiveFront 0 0 0", "legacyPerspectiveRight 0 0 0", "legacyPerspectiveBottomLeft 0 0 0",
        "legacyPerspectiveBottom 0 0 0", "legacyPerspectiveBottomRight 0 0 0", "orthographicFront 0 0 0", "isometricTopUp 45.2809 -35.3963 -60.1624",
        "isometricTopDown -45.2809 -35.3963 60.1624", "isometricBottomUp -45.2809 35.3963 -60.1624", "isometricBottomDown 45.2809 35.3963 60.1624", "isometricLeftUp -45 -35 0",
        "isometricLeftDown -45 35 0", "isometricRightUp 45 35 0", "isometricRightDown 45 -35 0", "isometricOffAxis1Left -64 18 0", "isometricOffAxis1Right 26 18 0",
        "isometricOffAxis1Top 53.4543 -58.7381 -57.6425", "isometricOffAxis2Left -26 18 0", "isometricOffAxis2Right 64 18 0", "isometricOffAxis2Top -53.4542 -58.7381 57.6425",
        "isometricOffAxis3Left -64 -18 0", "isometricOffAxis3Right 26 -18 0", "isometricOffAxis3Bottom 53.4543 58.7381 57.6426", "isometricOffAxis4Left -26 -18 0",
        "isometricOffAxis4Right 64 -18 0", "isometricOffAxis4Bottom -53.4542 58.7381 -57.6425", "obliqueTopLeft 0 0 0", "obliqueTop 0 0 0", "obliqueTopRight 0 0 0", "obliqueLeft 0 0 0",
        "obliqueRight 0 0 0", "obliqueBottomLeft 0 0 0", "obliqueBottom 0 0 0", "obliqueBottomRight 0 0 0", "perspectiveFront 0 0 0", "perspectiveLeft -20 0 0", "perspectiveRight 20 0 0",
        "perspectiveAbove 0 -20 0", "perspectiveBelow 0 20 0", "perspectiveAboveLeftFacing -14.3376 39.3065 18.8762", "perspectiveAboveRightFacing 14.3376 39.3065 -18.8762",
        "perspectiveContrastingLeftFacing -43.9389 10.3964 3.5535", "perspectiveContrastingRightFacing 43.9389 10.3964 -3.5535", "perspectiveHeroicLeftFacing -14.293 -11.0163 -2.6268",
        "perspectiveHeroicRightFacing 14.2931 -11.0163 2.6268", "perspectiveHeroicExtremeLeftFacing -34.4607 8.1224 2.9086", "perspectiveHeroicExtremeRightFacing 34.4607 8.1224 -2.9086",
        "perspectiveRelaxed 0 -50.4399 0", "perspectiveRelaxedModerately 0 -35.156 0",
    ];

    /// <summary>The lights (MsoLightRigType), from 1 on.</summary>
    static readonly string[] Lights =
    [
        "legacyFlat1", "legacyFlat2", "legacyFlat3", "legacyFlat4", "legacyNormal1", "legacyNormal2", "legacyNormal3", "legacyNormal4", "legacyHarsh1", "legacyHarsh2", "legacyHarsh3", "legacyHarsh4",
        "threePt", "balanced", "soft", "harsh", "flood", "contrasting", "morning", "sunrise", "sunset", "chilly", "freezing", "flat", "twoPt", "glow", "brightRoom",
    ];

    /// <summary>The materials (MsoPresetMaterial), from 1 on; the eighth is the one that is not named.</summary>
    static readonly string[] Materials =
    [
        "legacyMatte", "legacyPlastic", "legacyMetal", "legacyWireframe", "matte", "plastic", "metal", "warmMatte", "translucentPowder", "powder", "dkEdge", "softEdge", "clear", "flat", "softmetal",
    ];

    /// <summary>The bevels (MsoBevelType), from 1 on, which is none; the third is the one that is not named.</summary>
    static readonly string[] Bevels = ["none", "relaxedInset", "circle", "slope", "cross", "angle", "softRound", "convex", "coolSlant", "divot", "riblet", "hardEdge", "artDeco"];

    /// <summary>The names files have for cameras, lights, materials and bevels, in the order of their numbers for macros.</summary>
    public static string[] CameraNames { get; } = [.. Cameras.Select(c => c[..c.IndexOf(' ')])];

    public static string[] LightNames => Lights;

    public static string[] MaterialNames => Materials;

    public static string[] BevelNames => Bevels;

    /// <summary>The depths of Office 97 (MsoPresetThreeDFormat), from 1 on: the camera, its turns down and to the side where it has any, the depth in points and whether only edges are drawn.</summary>
    static readonly (string Camera, int Down, int Side, int Depth, bool Wire)[] Presets =
    [
        ("legacyObliqueTopRight", 0, 0, 36, false), ("legacyObliqueTopLeft", 0, 0, 36, false), ("legacyObliqueBottomLeft", 0, 0, 36, false), ("legacyObliqueTopRight", 0, 0, 36, true),
        ("perspectiveFront", 335, 25, 36, false), ("perspectiveFront", 335, 335, 36, false), ("legacyPerspectiveBottom", 0, 0, 72, false), ("legacyPerspectiveBottomLeft", 0, 0, 72, false),
        ("perspectiveFront", 25, 25, 36, false), ("perspectiveFront", 25, 335, 36, false), ("legacyPerspectiveTopRight", 0, 0, 72, false), ("legacyPerspectiveTop", 0, 0, 72, false),
        ("perspectiveFront", 335, 25, 72, false), ("perspectiveFront", 335, 335, 72, false), ("legacyPerspectiveBottom", 0, 0, 9600, false), ("legacyPerspectiveBottomLeft", 0, 0, 9600, false),
        ("perspectiveFront", 25, 25, 72, false), ("perspectiveFront", 25, 335, 72, false), ("legacyPerspectiveTopRight", 0, 0, 9600, false), ("legacyPerspectiveTop", 0, 0, 9600, false),
    ];

    /// <summary>Where the depth goes (MsoPresetExtrusionDirection), from 1 on.</summary>
    static readonly string[] Directions = ["BottomRight", "Bottom", "BottomLeft", "Right", "Front", "Left", "TopRight", "Top", "TopLeft"];

    /// <summary>Where the light comes from (MsoPresetLightingDirection), from 1 on: which of the four lights of a softness, and from which side.</summary>
    static readonly (int Light, string Side)[] LightDirections = [(2, "t"), (3, "r"), (4, "b"), (3, "t"), (1, "t"), (3, "b"), (4, "t"), (3, "l"), (2, "b")];

    static readonly string[] SceneOrder = ["camera", "lightRig", "backdrop", "extLst"], BodyOrder = ["bevelT", "bevelB", "extrusionClr", "contourClr", "extLst"];

    public FormatPlace Place => place;

    XElement? Scene => place.Properties?.Element(A + "scene3d");

    XElement? Body => place.Properties?.Element(A + "sp3d");

    XElement? Camera => Scene?.Element(A + "camera");

    XElement? Light => Scene?.Element(A + "lightRig");

    /// <summary>Whether what is drawn has a depth, a bevel, a camera or a light of its own.</summary>
    public bool Visible
    {
        get => Scene != null || Body is { } body && (body.HasElements || body.HasAttributes);
        set
        {
            if (value == Visible)
                return;
            place.Change(() =>
            {
                var properties = place.Made;
                if (value)
                {
                    foreach (var (uri, name) in new[] { (HiddenScene, "scene3d"), (HiddenBody, "sp3d") })
                    {
                        if (Dml.Extension(properties, uri) is { } kept)
                            Dml.Put(properties, new XElement(A + name, kept.Attributes().Where(a => !a.IsNamespaceDeclaration), kept.Elements()), place.Order);
                        Dml.Extend(properties, uri, null, place.Order);
                    }
                }
                else
                {
                    foreach (var (uri, name, hidden) in new[] { (HiddenScene, "scene3d", "hiddenScene3d"), (HiddenBody, "sp3d", "hiddenSp3d") })
                    {
                        if (properties.Element(A + name) is not { } said)
                            continue;
                        said.Remove();
                        Dml.Extend(properties, uri, new XElement(Dml.A14 + hidden, new XAttribute(XNamespace.Xmlns + "a14", Dml.A14.NamespaceName), said.Attributes(), said.Elements()), place.Order);
                    }
                }
            });
        }
    }

    /// <summary>The scene, made as Excel begins one: seen from the front, with three lights.</summary>
    XElement MadeScene()
    {
        var properties = place.Made;
        return properties.Element(A + "scene3d") ?? Dml.Put(properties, new XElement(A + "scene3d", new XElement(A + "camera", new XAttribute("prst", "orthographicFront")),
            new XElement(A + "lightRig", new XAttribute("rig", "threePt"), new XAttribute("dir", "t"))), place.Order);
    }

    void AlterScene(Action<XElement> change) => place.Change(() => change(MadeScene()));

    void AlterBody(Action<XElement> change) => place.Change(() =>
    {
        MadeScene();
        change(Dml.Child(place.Made, "sp3d", place.Order));
    });

    /// <summary>
    /// What setting one of the old properties makes of something flat: a depth of 36 points to the top right, a mat material, small bevels and a light from below (measured).
    /// </summary>
    void AlterOld(Action<XElement, XElement> change) => place.Change(() =>
    {
        var properties = place.Made;
        if (!Visible)
        {
            Dml.Put(properties, new XElement(A + "scene3d", new XElement(A + "camera", new XAttribute("prst", "legacyObliqueTopRight")), new XElement(A + "lightRig", new XAttribute("rig", "legacyFlat3"), new XAttribute("dir", "b"))), place.Order);
            XElement Bevel(string name) => new(A + name, new XAttribute("w", "13500"), new XAttribute("h", "13500"), new XAttribute("prst", "angle"));
            Dml.Put(properties, new XElement(A + "sp3d", new XAttribute("extrusionH", "457200"), new XAttribute("prstMaterial", "legacyMatte"), Bevel("bevelT"), Bevel("bevelB")), place.Order);
        }
        change(MadeScene(), Dml.Child(properties, "sp3d", place.Order));
    });

    // ---- The body

    /// <summary>How deep the body is, in points.</summary>
    public double Depth
    {
        get => Visible ? Dml.Number(Body, "extrusionH", 0) / 12700 : 36;
        set => AlterBody(body => body.SetAttributeValue("extrusionH", Dml.Text(value * 12700)));
    }

    public double Contour
    {
        get => Dml.Number(Body, "contourW", 0) / 12700;
        set => AlterBody(body => body.SetAttributeValue("contourW", Dml.Text(value * 12700)));
    }

    /// <summary>How far the body stands above the sheet, in points.</summary>
    public double Above
    {
        get => Dml.Number(Body, "z", 0) / 12700;
        set => AlterBody(body => body.SetAttributeValue("z", Dml.Text(value * 12700)));
    }

    public ColorSlot ExtrusionColor => Colored("extrusionClr", 0xFFFFFF);

    public ColorSlot ContourColor => Colored("contourClr", 0);

    public bool HasExtrusionColor => Body?.Element(A + "extrusionClr") != null;

    /// <summary>Gives the depth the color of what it is of again.</summary>
    public void DropExtrusionColor()
    {
        if (HasExtrusionColor)
            place.Change(() => Body!.Elements(A + "extrusionClr").Remove());
    }

    ColorSlot Colored(string name, int otherwise) => new(place, () => Dml.Color(Body?.Element(A + name)), color => 
    {
        MadeScene();
        Dml.Child(Dml.Child(place.Made, "sp3d", place.Order), name, BodyOrder).ReplaceNodes(color);
    }, otherwise);

    public int Material
    {
        get => (string?)Body?.Attribute("prstMaterial") is { } name ? Array.IndexOf(Materials, name) + 1 : 8;
        set => AlterOld((_, body) => body.SetAttributeValue("prstMaterial", value == 8 ? null : Materials[value - 1]));
    }

    public static int MaterialCount => Materials.Length;

    static string BevelName(bool top) => top ? "bevelT" : "bevelB";

    /// <summary>The number of a bevel (MsoBevelType), 1 for none.</summary>
    public int Bevel(bool top) => Body?.Element(A + BevelName(top)) is { } bevel ? Array.IndexOf(Bevels, (string?)bevel.Attribute("prst") ?? "circle") + 1 : 1;

    public void SetBevel(bool top, int number) => place.Change(() =>
    {
        if (number > 1)
            MadeScene();
        var body = Dml.Child(place.Made, "sp3d", place.Order);
        if (number == 1)
            body.Elements(A + BevelName(top)).Remove();
        else
            Dml.Child(body, BevelName(top), BodyOrder).SetAttributeValue("prst", number == 3 ? null : Bevels[number - 1]);
    });

    public static int BevelCount => Bevels.Length;

    /// <summary>How wide a bevel is, or how high, in points.</summary>
    public double BevelSize(bool top, bool wide) => Body?.Element(A + BevelName(top)) is { } bevel ? Dml.Number(bevel, wide ? "w" : "h", 76200) / 12700 : 0;

    public void SetBevelSize(bool top, bool wide, double points) => AlterBody(body => Dml.Child(body, BevelName(top), BodyOrder).SetAttributeValue(wide ? "w" : "h", Dml.Text(points * 12700)));

    // ---- The camera

    string CameraName => (string?)Camera?.Attribute("prst") ?? "orthographicFront";

    /// <summary>The number of the camera (MsoPresetCamera).</summary>
    public int CameraNumber
    {
        get => Array.FindIndex(Cameras, c => c.StartsWith(CameraName + " ", StringComparison.Ordinal)) + 1;
        set => AlterScene(scene => Dml.Child(scene, "camera", SceneOrder).ReplaceWith(new XElement(A + "camera", new XAttribute("prst", Cameras[value - 1].Split(' ')[0]))));
    }

    public static int CameraCount => Cameras.Length;

    public bool Perspective
    {
        get => CameraName.Contains("erspective", StringComparison.Ordinal);
        set => AlterScene(scene =>
        {
            if (value == Perspective)
                return;
            var camera = Dml.Child(scene, "camera", SceneOrder);
            camera.SetAttributeValue("prst", value ? "legacyPerspectiveFront" : "orthographicFront");
            if (camera.Element(A + "rot") == null)
                camera.Add(Turned(0, 0, 0));
        });
    }

    /// <summary>The angle the camera sees, in degrees: what cameras have that nothing says it of was measured.</summary>
    public double FieldOfView
    {
        get => Dml.Number(Camera, "fov") is { } said ? said / 60000 : CameraName.StartsWith("legacyPerspective", StringComparison.Ordinal) ? 65 : CameraName.StartsWith("perspectiveHeroicExtreme", StringComparison.Ordinal) ? 80 : 45;
        set => AlterScene(scene =>
        {
            // Only a camera that sees in perspective has one (measured: seen from the front nothing is written).
            if (Perspective)
                Dml.Child(scene, "camera", SceneOrder).SetAttributeValue("fov", Dml.Text(value * 60000));
        });
    }

    static XElement Turned(double x, double y, double z)
    {
        static string Angle(double degrees) => Dml.Text((degrees % 360 + 360) % 360 * 60000);
        return new XElement(A + "rot", new XAttribute("lat", Angle(y)), new XAttribute("lon", Angle(-x)), new XAttribute("rev", Angle(-z)));
    }

    static double Half(double degrees) => degrees > 180 ? degrees - 360 : degrees;

    /// <summary>How the body is turned: to the right, up and around, from -180 to 180 degrees.</summary>
    public (double X, double Y, double Z) Rotation
    {
        get
        {
            if (Camera?.Element(A + "rot") is { } rot)
            {
                double Angle(string name) => Dml.Number(rot, name, 0) / 60000;
                return (Half((360 - Angle("lon")) % 360), Half(Angle("lat")), Half((360 - Angle("rev")) % 360));
            }
            if (Camera == null || CameraNumber is not (> 0 and var number))
                return default;
            var said = Cameras[number - 1].Split(' ');
            double Told(int place) => double.Parse(said[place], CultureInfo.InvariantCulture);
            return (Told(1), Told(2), Told(3));
        }
        set => AlterScene(scene =>
        {
            var camera = Dml.Child(scene, "camera", SceneOrder);
            camera.Elements(A + "rot").Remove();
            camera.AddFirst(Turned(value.X, value.Y, value.Z));
        });
    }

    /// <summary>Turns the body as it stands around the sheet's upright line and then around the level one, whichever way it is turned already.</summary>
    public void TurnOnSheet(double across, double up)
    {
        // Measured: 25, -25, 15 turned by 10 and 10 are 10.7405, -31.4516, 20.9048. The turns follow one another as Y(x) X(y) Z(z), and what is added comes after them the other way round.
        var (x, y, z) = Rotation;
        var turned = Times(Times(Times(Times(Around(1, x), Around(0, y)), Around(2, z)), Around(1, -across)), Around(0, -up));
        static double Degrees(double radians) => radians * 180 / Math.PI;
        Rotation = (Degrees(Math.Atan2(turned[0, 2], turned[2, 2])), Degrees(-Math.Asin(Math.Clamp(turned[1, 2], -1, 1))), Degrees(Math.Atan2(turned[1, 0], turned[1, 1])));

        static double[,] Around(int axis, double degrees)
        {
            var (cos, sin) = (Math.Cos(degrees * Math.PI / 180), Math.Sin(degrees * Math.PI / 180));
            return axis switch
            {
                0 => new[,] { { 1, 0, 0 }, { 0, cos, -sin }, { 0, sin, cos } },
                1 => new[,] { { cos, 0, sin }, { 0, 1, 0 }, { -sin, 0, cos } },
                _ => new[,] { { cos, -sin, 0 }, { sin, cos, 0 }, { 0, 0, 1 } },
            };
        }

        static double[,] Times(double[,] a, double[,] b)
        {
            var made = new double[3, 3];
            for (var i = 0; i < 3; i++)
            {
                for (var j = 0; j < 3; j++)
                {
                    for (var k = 0; k < 3; k++)
                        made[i, j] += a[i, k] * b[k, j];
                }
            }
            return made;
        }
    }

    // ---- The light

    /// <summary>The number of the light (MsoLightRigType).</summary>
    public int LightNumber
    {
        get => (string?)Light?.Attribute("rig") is { } name ? Array.IndexOf(Lights, name) + 1 : 13;
        set => AlterScene(scene => Dml.Child(scene, "lightRig", SceneOrder).SetAttributeValue("rig", Lights[value - 1]));
    }

    public static int LightCount => Lights.Length;

    public double LightAngle
    {
        get => Dml.Number(Light?.Element(A + "rot"), "rev", 0) / 60000;
        set => AlterScene(scene =>
        {
            var light = Dml.Child(scene, "lightRig", SceneOrder);
            light.Elements(A + "rot").Remove();
            light.AddFirst(new XElement(A + "rot", new XAttribute("lat", "0"), new XAttribute("lon", "0"), new XAttribute("rev", Dml.Text((value % 360 + 360) % 360 * 60000))));
        });
    }

    /// <summary>Where the light comes from (MsoPresetLightingDirection); null for a light that is none of the old ones, except one from above.</summary>
    public int? LightDirection
    {
        get
        {
            var (number, side) = (LightNumber, (string?)Light?.Attribute("dir") ?? "t");
            if (number > 12)
                return Light?.Element(A + "rot") == null && side == "t" ? 2 : null;
            return Array.IndexOf(LightDirections, ((number - 1) % 4 + 1, side)) is >= 0 and var at ? at + 1 : null;
        }
        set => AlterOld((scene, _) =>
        {
            var (light, side) = LightDirections[value!.Value - 1];
            var rig = Dml.Child(scene, "lightRig", SceneOrder);
            var number = Array.IndexOf(Lights, (string?)rig.Attribute("rig"));
            rig.SetAttributeValue("rig", Lights[(number is >= 0 and < 12 ? number / 4 * 4 : 0) + light - 1]);
            rig.SetAttributeValue("dir", side);
        });
    }

    /// <summary>How soft the light is (MsoPresetLightingSoftness): 1 dim, 3 bright; null for a light that is none of the old ones.</summary>
    public int? LightSoftness
    {
        get => LightNumber is <= 12 and var number ? 3 - (number - 1) / 4 : null;
        set => AlterOld((scene, _) =>
        {
            var rig = Dml.Child(scene, "lightRig", SceneOrder);
            var number = Array.IndexOf(Lights, (string?)rig.Attribute("rig"));
            rig.SetAttributeValue("rig", Lights[(3 - value!.Value) * 4 + (number is >= 0 and < 12 ? number % 4 : 2)]);
        });
    }

    // ---- What Office 97 had

    public static int PresetCount => Presets.Length;

    /// <summary>One of the depths that have numbers (MsoPresetThreeDFormat).</summary>
    public void SetPreset(int number) => place.Change(() =>
    {
        var (camera, down, side, depth, wire) = Presets[number - 1];
        var properties = place.Made;
        var seen = new XElement(A + "camera", new XAttribute("prst", camera));
        if (down != 0)
            seen.Add(new XElement(A + "rot", new XAttribute("lat", Dml.Text(down * 60000.0)), new XAttribute("lon", Dml.Text(side * 60000.0)), new XAttribute("rev", "0")));
        var light = new XElement(A + "lightRig", new XAttribute("rig", "threePt"), new XAttribute("dir", "t"));
        Dml.Put(properties, new XElement(A + "scene3d", seen, light), place.Order);
        Dml.Put(properties, new XElement(A + "sp3d", new XAttribute("extrusionH", Dml.Text(depth * 12700.0)), new XAttribute("prstMaterial", wire ? "legacyWireframe" : "legacyMatte")), place.Order);
    });

    public static int DirectionCount => Directions.Length;

    /// <summary>Where the depth goes (MsoPresetExtrusionDirection); null for a camera that says nothing of it.</summary>
    public int? Direction
    {
        get
        {
            foreach (var way in new[] { "legacyOblique", "legacyPerspective" })
            {
                if (CameraName.StartsWith(way, StringComparison.Ordinal))
                    return Array.IndexOf(Directions, CameraName[way.Length..]) + 1;
            }
            return CameraName is "orthographicFront" or "perspectiveFront" ? 5 : null;
        }
        set => AlterOld((scene, _) =>
        {
            var camera = Dml.Child(scene, "camera", SceneOrder);
            var name = (Perspective ? "legacyPerspective" : "legacyOblique") + Directions[value!.Value - 1];
            camera.ReplaceWith(new XElement(A + "camera", new XAttribute("prst", name)));
        });
    }
}
