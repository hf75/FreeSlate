using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Odf;

/// <summary>
/// The depth of shapes and of bent letters: as the extrusion of OpenDocument, which knows one light from eight sides, a turn about two axes
/// and three kinds of material, and beside it in DrawingML's own words, for the edges, contours and materials an extrusion has no names for.
/// The reverse of OdfCustomShape.Solid.
/// </summary>
static class OdfSolidWriter
{
    static readonly XNamespace A = Ns.A;

    static XAttribute Draw(string name, object value) => new(OdfNs.Draw + name, value);

    static string N(double value) => OdfUnits.Text(value, 4);

    /// <summary>Gives a geometry the depth its shape has (a:scene3d and a:sp3d); one that is seen from the front and has no edges gets none.</summary>
    public static void Deepen(XElement geometry, XElement? scene, XElement? solid, ColorContext colors)
    {
        var camera = Camera.Read(scene);
        var preset = scene?.Element(A + "camera").Str("prst") ?? "orthographicFront";
        var legacy = preset.StartsWith("legacy", StringComparison.Ordinal);
        if ((camera == null || camera.Flat) && solid?.HasElements != true && (solid.Long("extrusionH") ?? 0) == 0 && (solid.Long("z") ?? 0) == 0 && solid.Str("prstMaterial") is null)
            return;
        if (legacy || camera is { Flat: false })
            geometry.Add(Extrusion(camera ?? new Camera(0, 0, 0, 45, false, false), preset, legacy, scene, solid));
        geometry.Add(new[] { scene ?? new XElement(A + "scene3d", new XElement(A + "camera", new XAttribute("prst", "orthographicFront")), new XElement(A + "lightRig", new XAttribute("rig", "threePt"), new XAttribute("dir", "t"))),
            solid ?? new XElement(A + "sp3d") }.Select(e => Plain(e, colors)));
    }

    /// <summary>The color of a body's sides as the style of its shape says it; null where they have the shape's own.</summary>
    public static XAttribute? Sides(XElement? solid, ColorContext colors) =>
        solid?.Element(A + "extrusionClr") is { } said && colors.ResolveChild(said) is { } color ? Draw("secondary-fill-color", color.ToHex()) : null;

    static IEnumerable<XAttribute> Extrusion(Camera camera, string preset, bool legacy, XElement? scene, XElement? solid)
    {
        static double Half(double degrees) => Math.IEEERemainder(degrees, 360) is var turn && Math.Abs(turn) < 0.005 ? 0 : turn;
        double Edge(string name) => solid?.Element(A + name) is { } edge ? edge.Long("h") ?? 76200 : 0;
        var depth = Math.Max(0, (solid.Long("extrusionH") ?? 0) + (legacy ? Edge("bevelT") + Edge("bevelB") : 0)) / OdfUnits.EmuPerPoint;
        var (across, down) = (preset.Contains("Left", StringComparison.Ordinal) ? -1 : preset.Contains("Right", StringComparison.Ordinal) ? 1 : 0, preset.Contains("Top", StringComparison.Ordinal) ? -1 : preset.Contains("Bottom", StringComparison.Ordinal) ? 1 : 0);
        if (!camera.Oblique && camera.Beside == (0, 0))
            (across, down) = (0, 0);
        var perspective = camera.Perspective || preset.StartsWith("legacyPerspective", StringComparison.Ordinal);
        yield return Draw("extrusion", "true");
        yield return Draw("extrusion-depth", $"{N(depth)}pt {N(depth > 0 ? Math.Clamp((solid.Long("z") ?? 0) / OdfUnits.EmuPerPoint / depth, -10, 10) : 0)}");
        yield return new XAttribute(OdfNs.Dr3d + "projection", perspective ? "perspective" : "parallel");
        yield return Draw("extrusion-viewpoint", $"({N(across * 3.472)}cm {N(down * 3.472)}cm 25cm)");
        yield return Draw("extrusion-origin", $"{N(across * 0.5)} {N(down * 0.5)}");
        yield return Draw("extrusion-skew", perspective || (across, down) == (0, 0) ? "0 0" : $"{(legacy ? 50 : 30)} {N(Math.Atan2(down, -across) * 180 / Math.PI)}");
        yield return Draw("extrusion-rotation-angle", $"{N(Half(-camera.Y))} {N(Half(-camera.X))}");

        // A rig of old names stands on one of eight sides or in front: its number says where, its direction turns it.
        if (scene?.Element(A + "lightRig") is { } light && light.Str("rig") is { } rig && rig.StartsWith("legacy", StringComparison.Ordinal))
        {
            var turns = light.Str("dir") switch { "r" => 1, "b" => 2, "l" => 3, "tr" => 1, "br" => 2, "bl" => 3, _ => 0 };
            var (x, y) = rig[^1] switch { '2' => (-1, -1), '3' => (-1, 0), '4' => (-1, 1), _ => (0, 0) };
            for (; turns > 0; turns--)
                (x, y) = (-y, x);
            yield return Draw("extrusion-first-light-direction", $"({x * 50000} {y * 50000} 10000)");
            yield return Draw("extrusion-second-light-direction", $"({-x * 50000} {-y * 50000} 10000)");
            var (around, first, second) = rig.Contains("Harsh", StringComparison.Ordinal) ? (6, 79, 21) : rig.Contains("Normal", StringComparison.Ordinal) ? (15, 67, 37) : (34, 66, 66);
            yield return Draw("extrusion-brightness", $"{around}%");
            yield return Draw("extrusion-first-light-level", $"{first}%");
            yield return Draw("extrusion-second-light-level", $"{second}%");
        }
        var material = solid.Str("prstMaterial") ?? "warmMatte";
        if (material is "legacyWireframe")
            yield return new XAttribute(OdfNs.Dr3d + "shade-mode", "draft");
        yield return Draw("extrusion-metal", material is "legacyMetal" or "metal" or "softmetal" or "dkEdge" ? "true" : "false");
        yield return Draw("extrusion-specularity", material is "legacyMetal" or "metal" or "softmetal" or "dkEdge" ? "122%" : material is "legacyPlastic" or "plastic" or "clear" ? "80%" : "0%");
        yield return Draw("extrusion-color", solid?.Element(A + "extrusionClr") != null ? "true" : "false");
    }

    /// <summary>What a file says of a scene or a body, with the colors it means by their names.</summary>
    static XElement Plain(XElement said, ColorContext colors)
    {
        var result = new XElement(said.Name, said.Attributes().Where(a => !a.IsNamespaceDeclaration), said.Elements().Where(e => e.Name.Namespace == A && e.Name.LocalName != "extLst").Select(e => new XElement(e)));
        foreach (var (copy, own) in result.Elements().Zip(said.Elements().Where(e => e.Name.Namespace == A && e.Name.LocalName != "extLst")))
        {
            if (own.Name.LocalName is "extrusionClr" or "contourClr" && colors.ResolveChild(own) is { } color)
                copy.ReplaceNodes(OdfPaint.Color(color.ToHex()[1..], color.A));
        }
        return result;
    }
}
