using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Drawing.Geometry;

public sealed record Guide(string Name, string Formula);

/// <summary>One path command; arguments are guide names or numbers.</summary>
public sealed record PathCommand(string Kind, string[] Args);

/// <summary>A path of a shape geometry; W/H give its own coordinate space if set.</summary>
/// <summary>A path of a geometry; ExtrusionOk is false for paths a 3D extrusion leaves flat (a:path/@extrusionOk).</summary>
public sealed record PathDefinition(double? W, double? H, string Fill, bool Stroke, List<PathCommand> Commands, bool ExtrusionOk = true);

/// <summary>
/// A shape geometry in the DrawingML formula language (ECMA-376 Part 1, §20.1.9): adjust values, guides,
/// text rectangle and paths. Preset definitions and a:custGeom share this structure.
/// </summary>
public sealed class GeometryDefinition
{
    public List<Guide> AdjustValues { get; } = [];
    public List<Guide> Guides { get; } = [];
    public (string L, string T, string R, string B)? TextRect { get; private set; }
    public List<PathDefinition> Paths { get; } = [];

    /// <summary>The places connectors hold on to (a:cxnLst): where they are and the angle a connector arrives at, as names of guides or numbers.</summary>
    public List<(string X, string Y, string Angle)> Sites { get; } = [];

    /// <summary>Whether a path gradient may follow the outline (path="shape"); false for some presets (see PresetGeometries).</summary>
    public bool ShadeShape { get; set; } = true;

    /// <summary>Whether the corners of its line are pointed where the line says they are round (see PresetGeometries).</summary>
    public bool Pointed { get; set; }

    /// <summary>Parses a geometry element: a preset from presetShapeDefinitions.xml or an a:custGeom.</summary>
    public static GeometryDefinition Parse(XElement geometry)
    {
        var def = new GeometryDefinition();
        XElement? Child(string name) => geometry.Elements().FirstOrDefault(e => e.Name.LocalName == name);

        foreach (var gd in Child("avLst")?.Elements() ?? [])
            def.AdjustValues.Add(new Guide(gd.Str("name") ?? "", gd.Str("fmla") ?? "val 0"));
        foreach (var gd in Child("gdLst")?.Elements() ?? [])
            def.Guides.Add(new Guide(gd.Str("name") ?? "", gd.Str("fmla") ?? "val 0"));
        if (Child("rect") is { } rect)
            def.TextRect = (rect.Str("l") ?? "l", rect.Str("t") ?? "t", rect.Str("r") ?? "r", rect.Str("b") ?? "b");

        foreach (var site in Child("cxnLst")?.Elements() ?? [])
        {
            var position = site.Elements().FirstOrDefault(e => e.Name.LocalName == "pos");
            def.Sites.Add((position?.Str("x") ?? "0", position?.Str("y") ?? "0", site.Str("ang") ?? "0"));
        }

        foreach (var path in Child("pathLst")?.Elements() ?? [])
        {
            var commands = new List<PathCommand>();
            foreach (var cmd in path.Elements())
            {
                var points = cmd.Elements().Where(p => p.Name.LocalName == "pt").ToList();
                commands.Add(cmd.Name.LocalName switch
                {
                    "arcTo" => new PathCommand("arcTo", [cmd.Str("wR") ?? "0", cmd.Str("hR") ?? "0", cmd.Str("stAng") ?? "0", cmd.Str("swAng") ?? "0"]),
                    "close" => new PathCommand("close", []),
                    var kind => new PathCommand(kind, points.SelectMany(p => new[] { p.Str("x") ?? "0", p.Str("y") ?? "0" }).ToArray()),
                });
            }
            // A figure closed before its first line is closed behind its last (the accent bars of callouts: Word and PowerPoint draw them as
            // a line there and back, whose corners make round ends of a line with round corners).
            for (var i = 0; i + 1 < commands.Count; i++)
            {
                if (commands[i].Kind != "moveTo" || commands[i + 1].Kind != "close" || commands.FindIndex(i + 2, c => c.Kind is "moveTo" or "close") is var end && end == i + 2)
                    continue;
                if (end < 0 && i + 2 < commands.Count || end > 0 && commands[end].Kind == "moveTo")
                    commands.Insert(end < 0 ? commands.Count : end, commands[i + 1]);
                commands.RemoveAt(i + 1);
            }
            def.Paths.Add(new PathDefinition(
                Number(path.Str("w")),
                Number(path.Str("h")),
                path.Str("fill") ?? "norm",
                path.Bool("stroke") ?? true,
                commands,
                path.Bool("extrusionOk") ?? true));
        }
        return def;
    }

    static double? Number(string? s) =>
        double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0 ? v : null;
}
