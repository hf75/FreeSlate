using System.Globalization;
using System.Security;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Editor.Asking;

/// <summary>
/// WordArt of Word's (```wordart …): Word's 15 built-in WordArt gallery styles (theme-aware w14:schemeClr fills, gradients,
/// outlines, shadows, glows, reflections, 3D bevels/extrusions and materials), all 41 OOXML text warp presets (a:prstTxWarp)
/// and 3D text camera tilts (wps:bodyPr/a:scene3d), plus lossless reading back from an existing WordArt drawing.
/// </summary>
static class WordArts
{
    const double EmuPerPoint = 12700;

    /// <summary>A colour specification: either a DrawingML/Word theme scheme colour with optional tint/shade or a fixed 6-digit hex.</summary>
    readonly record struct ColorSpec(string? Scheme, string? Hex, int? Tint = null, int? Shade = null)
    {
        public string Label => Scheme ?? "#" + Hex!;

        public string W14Xml(int? transparency = null)
        {
            var mods = new StringBuilder();
            if (Tint is { } t) mods.Append($"<w14:tint w14:val=\"{t}\"/>");
            if (Shade is { } s) mods.Append($"<w14:shade w14:val=\"{s}\"/>");
            if (transparency is { } a) mods.Append($"<w14:alpha w14:val=\"{a}\"/>");
            if (Scheme != null)
                return mods.Length > 0
                    ? $"<w14:schemeClr w14:val=\"{Scheme}\">{mods}</w14:schemeClr>"
                    : $"<w14:schemeClr w14:val=\"{Scheme}\"/>";
            return mods.Length > 0
                ? $"<w14:srgbClr w14:val=\"{Hex}\">{mods}</w14:srgbClr>"
                : $"<w14:srgbClr w14:val=\"{Hex}\"/>";
        }

        public string WordColorXml()
        {
            if (Scheme != null)
            {
                var (theme, fallback) = ThemeFallback(Scheme);
                return theme != null
                    ? $"<w:color w:val=\"{fallback}\" w:themeColor=\"{theme}\"/>"
                    : $"<w:color w:val=\"{fallback}\"/>";
            }
            return $"<w:color w:val=\"{Hex}\"/>";
        }
    }

    sealed record Preset(
        string Name,
        ColorSpec[]? Fill,        // null = noFill (hollow)
        int GradientAngle = 90,
        ColorSpec? Outline = null,
        double OutlineWidth = 1.0,
        string Shadow = "soft",
        ColorSpec? ShadowColor = null,
        ColorSpec? Glow = null,
        double GlowSize = 8.0,
        string? Reflection = null,
        string? Bevel = null,
        double Depth = 0,
        string? Material = null,
        string? LightRig = null);

    static readonly ColorSpec Tx1 = new("tx1", null);
    static readonly ColorSpec Bg1 = new("bg1", null);
    static readonly ColorSpec Acc1 = new("accent1", null);
    static readonly ColorSpec Acc2 = new("accent2", null);
    static readonly ColorSpec Acc4 = new("accent4", null);
    static readonly ColorSpec Acc5 = new("accent5", null);
    static readonly ColorSpec Acc6 = new("accent6", null);

    /// <summary>Word's 15 built-in WordArt gallery styles (3 rows x 5 columns, theme-aware).</summary>
    static readonly Preset[] Gallery =
    [
        // Row 1: Solid fills, outlines, shadows & glow
        new("black", [Tx1], Shadow: "soft"),
        new("blue", [Acc1], Shadow: "soft"),
        new("white-outline", [Bg1], Outline: Acc1, OutlineWidth: 0.75, Shadow: "hard", ShadowColor: Acc1 with { Shade = 60000 }),
        new("orange", [Acc2], Outline: Bg1, OutlineWidth: 0.75, Shadow: "none", Glow: Acc2, GlowSize: 5.0),
        new("gold-glow", [Acc4], Shadow: "soft", Glow: Acc4, GlowSize: 8.0),
        // Row 2: Gradients, reflections & hollow/outlined styles
        new("gradient-gray", [Tx1 with { Tint = 55000 }, Tx1 with { Tint = 92000 }], GradientAngle: 90, Shadow: "none", Reflection: "tight"),
        new("gradient-blue", [Acc1 with { Tint = 62000 }, Acc1, Acc1 with { Shade = 68000 }], GradientAngle: 90, Shadow: "none", Reflection: "tight"),
        new("gradient-orange", [Acc2 with { Tint = 65000 }, Acc2, Acc2 with { Shade = 68000 }], GradientAngle: 90, Shadow: "soft"),
        new("outline-blue", null, Outline: Acc1, OutlineWidth: 1.5, Shadow: "soft"),
        new("outline-green", [Bg1], Outline: Acc6, OutlineWidth: 1.25, Shadow: "none", Glow: Acc6, GlowSize: 6.0),
        // Row 3: 3D bevels, metallic & perspective shadow
        new("bevel-blue", [Acc1], Shadow: "soft", Bevel: "circle", Depth: 4, Material: "plastic"),
        new("bevel-orange", [Acc2], Shadow: "none", Reflection: "tight", Bevel: "relaxedInset", Depth: 4, Material: "warmMatte"),
        new("bevel-green", [Acc6], Shadow: "soft", Bevel: "angle", Depth: 5, Material: "plastic"),
        new("metallic", [Tx1 with { Tint = 62000 }, Tx1 with { Tint = 82000 }, Tx1 with { Tint = 96000 }], GradientAngle: 90,
            Outline: Tx1 with { Tint = 80000 }, OutlineWidth: 0.5, Shadow: "soft",
            Bevel: "convex", Depth: 6, Material: "metal", LightRig: "contrasting"),
        new("perspective", [Acc5], Outline: Acc5 with { Shade = 70000 }, OutlineWidth: 0.75, Shadow: "perspective", Bevel: "angle", Depth: 3, Material: "plastic"),
    ];

    static readonly Dictionary<string, Preset> PresetMap = BuildPresetMap();

    static Dictionary<string, Preset> BuildPresetMap()
    {
        var map = new Dictionary<string, Preset>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < Gallery.Length; i++)
        {
            var p = Gallery[i];
            map[p.Name] = p;
            map["style" + (i + 1).ToString(CultureInfo.InvariantCulture)] = p;
        }
        map["fill-black"] = Gallery[0];
        map["accent1"] = Gallery[1];
        map["accent1-shadow"] = Gallery[1];
        map["hollow"] = Gallery[2];
        map["outline-accent1"] = Gallery[2];
        map["accent2"] = Gallery[3];
        map["accent2-outline"] = Gallery[3];
        map["accent4-glow"] = Gallery[4];
        map["glow"] = Gallery[4];
        map["gray-gradient"] = Gallery[5];
        map["blue-gradient"] = Gallery[6];
        map["orange-gradient"] = Gallery[7];
        map["blue-outline"] = Gallery[8];
        map["green-outline"] = Gallery[9];
        map["accent6-outline"] = Gallery[9];
        map["metal"] = Gallery[13];
        map["silver"] = Gallery[13];
        map["shadow-perspective"] = Gallery[14];
        return map;
    }

    static readonly (string Alias, string Preset)[] WarpPairs =
    [
        ("none", "textNoShape"),
        ("square", "textPlain"),
        ("arch", "textArchUp"),
        ("arch-down", "textArchDown"),
        ("arch-pour", "textArchUpPour"),
        ("arch-down-pour", "textArchDownPour"),
        ("circle", "textCircle"),
        ("circle-pour", "textCirclePour"),
        ("button", "textButton"),
        ("button-pour", "textButtonPour"),
        ("curve", "textCurveUp"),
        ("curve-down", "textCurveDown"),
        ("wave", "textWave1"),
        ("wave2", "textWave2"),
        ("wave4", "textWave4"),
        ("double-wave", "textDoubleWave1"),
        ("inflate", "textInflate"),
        ("deflate", "textDeflate"),
        ("inflate-top", "textInflateTop"),
        ("inflate-bottom", "textInflateBottom"),
        ("deflate-top", "textDeflateTop"),
        ("deflate-bottom", "textDeflateBottom"),
        ("deflate-inflate", "textDeflateInflate"),
        ("deflate-inflate-deflate", "textDeflateInflateDeflate"),
        ("slant-up", "textSlantUp"),
        ("slant-down", "textSlantDown"),
        ("triangle", "textTriangle"),
        ("triangle-down", "textTriangleInverted"),
        ("chevron", "textChevron"),
        ("chevron-down", "textChevronInverted"),
        ("can", "textCanUp"),
        ("can-down", "textCanDown"),
        ("fade-right", "textFadeRight"),
        ("fade-left", "textFadeLeft"),
        ("fade-up", "textFadeUp"),
        ("fade-down", "textFadeDown"),
        ("cascade-up", "textCascadeUp"),
        ("cascade-down", "textCascadeDown"),
        ("ring", "textRingInside"),
        ("ring-outside", "textRingOutside"),
        ("stop", "textStop"),
    ];

    static readonly Dictionary<string, string> WarpAliases = BuildWarpAliases();
    static readonly Dictionary<string, string> WarpReverse = WarpPairs.ToDictionary(p => p.Preset, p => p.Alias, StringComparer.Ordinal);

    static Dictionary<string, string> BuildWarpAliases()
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (alias, preset) in WarpPairs)
        {
            map[alias] = preset;
            map[preset] = preset;
        }
        map[""] = "textNoShape";
        map["straight"] = "textNoShape";
        map["plain"] = "textPlain";
        map["stretch"] = "textPlain";
        map["arch-up"] = "textArchUp";
        map["archup"] = "textArchUp";
        map["arch-up-pour"] = "textArchUpPour";
        map["archdown"] = "textArchDown";
        map["curve-up"] = "textCurveUp";
        map["wave1"] = "textWave1";
        map["doublewave"] = "textDoubleWave1";
        map["double-wave1"] = "textDoubleWave1";
        map["triangle-up"] = "textTriangle";
        map["chevron-up"] = "textChevron";
        map["can-up"] = "textCanUp";
        map["ring-in"] = "textRingInside";
        map["ring-inside"] = "textRingInside";
        map["ring-out"] = "textRingOutside";
        return map;
    }

    static readonly (string Alias, string Preset)[] BevelPairs =
    [
        ("round", "circle"),
        ("angle", "angle"),
        ("relaxed", "relaxedInset"),
        ("slope", "slope"),
        ("cross", "cross"),
        ("convex", "convex"),
        ("artdeco", "artDeco"),
        ("coolslant", "coolSlant"),
        ("divot", "divot"),
        ("riblet", "riblet"),
        ("hardedge", "hardEdge"),
        ("softround", "softRound"),
    ];

    static readonly Dictionary<string, string> BevelAliases = BuildSimpleMap(BevelPairs, ("circle", "circle"), ("yes", "circle"));
    static readonly Dictionary<string, string> BevelReverse = BevelPairs.ToDictionary(p => p.Preset, p => p.Alias, StringComparer.OrdinalIgnoreCase);

    static readonly (string Alias, string Preset)[] MaterialPairs =
    [
        ("plastic", "plastic"),
        ("metal", "metal"),
        ("matte", "matte"),
        ("warmMatte", "warmMatte"),
        ("dkEdge", "dkEdge"),
        ("softEdge", "softEdge"),
        ("flat", "flat"),
        ("powder", "powder"),
        ("translucentPowder", "translucentPowder"),
        ("clear", "clear"),
    ];

    static readonly Dictionary<string, string> MaterialAliases = BuildSimpleMap(MaterialPairs, ("warm-matte", "warmMatte"), ("dark-edge", "dkEdge"), ("soft-edge", "softEdge"));

    static readonly (string Alias, string Camera)[] TiltPairs =
    [
        ("above", "perspectiveAbove"),
        ("below", "perspectiveBelow"),
        ("left", "perspectiveLeft"),
        ("right", "perspectiveRight"),
        ("relaxed", "perspectiveRelaxed"),
        ("rising", "isometricRightUp"),
        ("falling", "isometricRightDown"),
        ("heroic", "perspectiveHeroicLeftFacing"),
    ];

    static readonly Dictionary<string, string> TiltAliases = BuildSimpleMap(TiltPairs, ("lying", "perspectiveRelaxed"), ("perspective", "perspectiveRelaxed"));
    static readonly Dictionary<string, string> TiltReverse = TiltPairs.ToDictionary(p => p.Camera, p => p.Alias, StringComparer.OrdinalIgnoreCase);

    static readonly Dictionary<string, string> NamedColors = new(StringComparer.OrdinalIgnoreCase)
    {
        ["black"] = "000000", ["white"] = "FFFFFF", ["gray"] = "595959", ["grey"] = "595959",
        ["red"] = "C00000", ["darkred"] = "8B0000", ["orange"] = "ED7D31", ["gold"] = "FFC000",
        ["yellow"] = "FFC000", ["green"] = "548235", ["teal"] = "008080", ["blue"] = "2F5597",
        ["darkblue"] = "1F3A93", ["navy"] = "1F3A93", ["purple"] = "7030A0", ["violet"] = "7030A0",
        ["rose"] = "C2436B", ["pink"] = "C2436B",
    };

    static readonly Dictionary<string, string> ThemeAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["tx1"] = "tx1", ["text1"] = "tx1", ["dk1"] = "dk1", ["dark1"] = "dk1",
        ["bg1"] = "bg1", ["background1"] = "bg1", ["lt1"] = "lt1", ["light1"] = "lt1",
        ["tx2"] = "tx2", ["text2"] = "tx2", ["dk2"] = "dk2", ["dark2"] = "dk2",
        ["bg2"] = "bg2", ["background2"] = "bg2", ["lt2"] = "lt2", ["light2"] = "lt2",
        ["accent1"] = "accent1", ["accent2"] = "accent2", ["accent3"] = "accent3",
        ["accent4"] = "accent4", ["accent5"] = "accent5", ["accent6"] = "accent6",
        ["hlink"] = "hlink", ["hyperlink"] = "hlink", ["folhlink"] = "folHlink",
    };

    static Dictionary<string, string> BuildSimpleMap((string Alias, string Value)[] pairs, params (string Extra, string Value)[] extras)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (alias, value) in pairs)
        {
            map[alias] = value;
            map[value] = value;
        }
        foreach (var (extra, value) in extras)
            map[extra] = value;
        return map;
    }

    /// <summary>The OOXML text warp preset name for a short alias or ECMA-376 name; null when unknown.</summary>
    public static string? WarpPreset(string? given)
    {
        var key = given?.Trim() ?? "";
        if (WarpAliases.TryGetValue(key, out var known))
            return known;
        if (key.StartsWith("text", StringComparison.OrdinalIgnoreCase) && key.Length > 4)
        {
            var candidate = "text" + char.ToUpperInvariant(key[4]) + key[5..];
            if (FreeSlate.Pptx.TextWarp.Definition(candidate) != null)
                return candidate;
        }
        return null;
    }

    /// <summary>The short alias of an OOXML text warp preset, or its OOXML name if no short alias exists.</summary>
    public static string ShapeName(string warp) =>
        WarpReverse.TryGetValue(warp, out var alias) ? alias : warp;

    /// <summary>Builds a Word-identical WordArt drawing from a fenced ```wordart block.</summary>
    public static Markup.Made Of(Notation.Fenced art, Markup.Place place)
    {
        var lines = art.Body.Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
        if (lines.Count == 0)
            return new("", [], [], Problem: "A wordart block holds its text.");
        var settings = art.Settings;

        // 1. Optional gallery style preset (15 Word built-in styles)
        Preset? preset = null;
        if (settings.GetValueOrDefault("style") is { Length: > 0 } styleName)
        {
            if (!PresetMap.TryGetValue(styleName.Trim(), out preset))
                return new("", [], [], Problem: $"style={styleName} is not a WordArt style (black, blue, white-outline, orange, gold-glow, gradient-gray, gradient-blue, gradient-orange, outline-blue, outline-green, bevel-blue, bevel-orange, bevel-green, metallic, perspective).");
        }

        // 2. Warp shape (all 41 OOXML presets)
        var rawShape = settings.GetValueOrDefault("shape") ?? settings.GetValueOrDefault("warp");
        var shape = rawShape == null ? "textNoShape" : WarpPreset(rawShape);
        if (shape == null)
            return new("", [], [], Problem: $"shape={rawShape} is not a WordArt transform (none, arch, arch-down, circle, button, wave, wave2, double-wave, inflate, deflate, slant-up, slant-down, triangle, chevron, can, fade-right, cascade-up, ring, stop, square, or any OOXML text* preset).");

        // 3. 3D text camera tilt on wps:bodyPr
        string? tiltCamera = null;
        if (settings.GetValueOrDefault("tilt") is { Length: > 0 } rawTilt && rawTilt.Trim().ToLowerInvariant() is not ("none" or "no" or "flat"))
        {
            if (!TiltAliases.TryGetValue(rawTilt.Trim(), out tiltCamera))
                return new("", [], [], Problem: $"tilt={rawTilt} is not a 3D rotation (above, below, left, right, relaxed, rising, falling, heroic, none).");
        }

        // 4. Size, font, bold, italic
        var size = double.TryParse(settings.GetValueOrDefault("size")?.Replace("pt", "", StringComparison.OrdinalIgnoreCase).Trim(),
            NumberStyles.Float, CultureInfo.InvariantCulture, out var givenSize)
            ? Math.Clamp(givenSize, 8, 200) : 40;
        var bold = settings.GetValueOrDefault("bold")?.Trim().ToLowerInvariant() is not ("no" or "false" or "0");
        var italic = settings.GetValueOrDefault("italic")?.Trim().ToLowerInvariant() is "yes" or "true" or "1";
        var font = settings.GetValueOrDefault("font")?.Trim();

        // 5. Fill (theme colour, hex, named colour, 2-3 stop gradient, or none)
        ColorSpec[]? fill = preset != null ? preset.Fill : [Acc1];
        var gradientAngle = preset?.GradientAngle ?? 0;
        if ((settings.GetValueOrDefault("fill") ?? settings.GetValueOrDefault("color")) is { Length: > 0 } rawFill)
        {
            var trimmed = rawFill.Trim();
            if (trimmed.Equals("none", StringComparison.OrdinalIgnoreCase) || trimmed.Equals("transparent", StringComparison.OrdinalIgnoreCase))
                fill = null;
            else
            {
                var parsed = trimmed.Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                    .Select(ParseColor).Take(3).ToList();
                if (parsed.Count == 0 || parsed.Any(c => c == null))
                    return new("", [], [], Problem: $"fill={rawFill} contains an unknown colour (use accent1..accent6, tx1, bg1, #RRGGBB, a colour name, comma-separated gradient stops, or none).");
                fill = [.. parsed.Select(c => c!.Value)];
                if (!settings.ContainsKey("angle"))
                    gradientAngle = preset != null && fill.Length > 1 ? preset.GradientAngle : 0;
            }
        }
        if (settings.GetValueOrDefault("angle") is { Length: > 0 } rawAngle
            && double.TryParse(rawAngle.Trim().TrimEnd('°'), NumberStyles.Float, CultureInfo.InvariantCulture, out var ang))
            gradientAngle = (int)Math.Round(((ang % 360) + 360) % 360);

        // 6. Outline
        ColorSpec? outline = preset?.Outline;
        var outlineWidth = preset?.OutlineWidth ?? 1.0;
        if (settings.GetValueOrDefault("outline") is { Length: > 0 } rawOutline)
        {
            if (rawOutline.Trim().ToLowerInvariant() is "none" or "no" or "false")
                outline = null;
            else if (ParseColor(rawOutline) is { } oc)
                outline = oc;
            else
                return new("", [], [], Problem: $"outline={rawOutline} is not a colour (accent1..accent6, tx1, bg1, #RRGGBB, a colour name, or none).");
        }
        if (settings.GetValueOrDefault("outline-width") is { Length: > 0 } rawOw
            && double.TryParse(rawOw.Replace("pt", "", StringComparison.OrdinalIgnoreCase).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var ow))
            outlineWidth = Math.Clamp(ow, 0.25, 12);

        // 7. Glow
        ColorSpec? glow = preset?.Glow;
        var glowSize = preset?.GlowSize ?? 8.0;
        if (settings.GetValueOrDefault("glow") is { Length: > 0 } rawGlow)
        {
            if (rawGlow.Trim().ToLowerInvariant() is "none" or "no" or "false")
                glow = null;
            else if (ParseColor(rawGlow) is { } gc)
                glow = gc;
            else
                return new("", [], [], Problem: $"glow={rawGlow} is not a colour (accent1..accent6, #RRGGBB, a colour name, or none).");
        }
        if (settings.GetValueOrDefault("glow-size") is { Length: > 0 } rawGs
            && double.TryParse(rawGs.Replace("pt", "", StringComparison.OrdinalIgnoreCase).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var gs))
            glowSize = Math.Clamp(gs, 1, 36);

        // 8. Shadow (soft, hard, perspective, none, or custom colour)
        var shadowKind = preset?.Shadow ?? "soft";
        ColorSpec? shadowColor = preset?.ShadowColor;
        if (settings.GetValueOrDefault("shadow") is { Length: > 0 } rawShadow)
        {
            var s = rawShadow.Trim().ToLowerInvariant();
            if (s is "none" or "no" or "false" or "0")
                (shadowKind, shadowColor) = ("none", null);
            else if (s is "soft" or "yes" or "true" or "1")
                (shadowKind, shadowColor) = ("soft", null);
            else if (s is "hard" or "sharp")
                (shadowKind, shadowColor) = ("hard", null);
            else if (s is "perspective" or "cast")
                (shadowKind, shadowColor) = ("perspective", null);
            else if (ParseColor(rawShadow) is { } sc)
                (shadowKind, shadowColor) = ("color", sc);
            else
                return new("", [], [], Problem: $"shadow={rawShadow} is not valid (soft, hard, perspective, none, or a colour).");
        }

        // 9. Reflection (tight, half, full, none)
        var reflection = preset?.Reflection;
        if (settings.GetValueOrDefault("reflection") is { Length: > 0 } rawRefl)
        {
            var r = rawRefl.Trim().ToLowerInvariant();
            if (r is "none" or "no" or "false" or "0")
                reflection = null;
            else if (r is "tight" or "yes" or "true" or "1")
                reflection = "tight";
            else if (r is "half" or "medium")
                reflection = "half";
            else if (r is "full" or "strong")
                reflection = "full";
            else
                return new("", [], [], Problem: $"reflection={rawRefl} is not valid (tight, half, full, none).");
        }

        // 10. 3D bevel, extrusion depth & material
        var bevel = preset?.Bevel;
        var depth = preset?.Depth ?? 0;
        var material = preset?.Material;
        var lightRig = preset?.LightRig;
        if (settings.GetValueOrDefault("bevel") is { Length: > 0 } rawBevel)
        {
            var b = rawBevel.Trim().ToLowerInvariant();
            if (b is "none" or "no" or "false" or "0")
                bevel = null;
            else if (BevelAliases.TryGetValue(b, out var bp))
            {
                bevel = bp;
                if (depth <= 0 && !settings.ContainsKey("depth"))
                    depth = 4;
            }
            else
                return new("", [], [], Problem: $"bevel={rawBevel} is not a 3D bevel (round, angle, relaxed, slope, cross, convex, artdeco, coolslant, divot, riblet, hardedge, softround, none).");
        }
        if (settings.GetValueOrDefault("depth") is { Length: > 0 } rawDepth)
        {
            if (double.TryParse(rawDepth.Replace("pt", "", StringComparison.OrdinalIgnoreCase).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
                depth = Math.Clamp(d, 0, 72);
            else
                return new("", [], [], Problem: $"depth={rawDepth} is not a depth in points (e.g. 4pt, 8pt).");
        }
        if (settings.GetValueOrDefault("material") is { Length: > 0 } rawMat)
        {
            if (!MaterialAliases.TryGetValue(rawMat.Trim(), out material))
                return new("", [], [], Problem: $"material={rawMat} is not a 3D material (plastic, metal, matte, warmMatte, dkEdge, softEdge, flat, powder, translucentPowder, clear).");
        }

        // 11. Sizing (width & smart height accounting for wrapped lines, circular warps, reflection, perspective shadow & tilt)
        var width = Math.Clamp(Markup.Length(settings.GetValueOrDefault("width"), place.TextWidth) ?? place.TextWidth, 36, place.TextWidth);
        var estLines = shape == "textNoShape"
            ? lines.Sum(l => Math.Max(1, (int)Math.Ceiling(l.Length * size * 0.62 / Math.Max(40, width))))
            : lines.Count;
        var defaultHeight = shape switch
        {
            "textNoShape" => size * estLines * 1.45,
            "textCircle" or "textCirclePour" or "textButton" or "textButtonPour" or "textRingInside" or "textRingOutside"
                => Math.Max(size * Math.Max(lines.Count, 2) * 1.9, Math.Min(width * 0.55, size * 4.5)),
            _ => size * lines.Count * 2.1,
        };
        if (reflection != null)
            defaultHeight += size * (reflection == "full" ? 0.95 : reflection == "half" ? 0.65 : 0.45);
        if (shadowKind == "perspective" && shape == "textNoShape")
            defaultHeight += size * 0.45;
        if (tiltCamera != null)
            defaultHeight *= 1.25;
        var explicitHeight = Markup.Length(settings.GetValueOrDefault("height"), place.TextWidth);
        var autoFit = shape == "textNoShape" && tiltCamera == null && explicitHeight == null && reflection == null && shadowKind != "perspective";
        var height = Math.Max(24, explicitHeight ?? defaultHeight);
        var (cx, cy) = ((long)Math.Round(width * EmuPerPoint), (long)Math.Round(height * EmuPerPoint));

        // 12. Build w:rPr in exact OOXML + MS-DOCX w14 child order
        var rPr = new StringBuilder();
        if (!string.IsNullOrEmpty(font))
        {
            var family = Escape(font);
            rPr.Append($"<w:rFonts w:ascii=\"{family}\" w:hAnsi=\"{family}\" w:eastAsia=\"{family}\" w:cs=\"{family}\"/>");
        }
        if (bold) rPr.Append("<w:b/><w:bCs/>");
        if (italic) rPr.Append("<w:i/><w:iCs/>");
        var baseColor = fill is { Length: > 0 } ? fill[0] : outline ?? Acc1;
        rPr.Append(baseColor.WordColorXml());
        var halfPoints = ((int)Math.Round(size * 2)).ToString(CultureInfo.InvariantCulture);
        rPr.Append($"<w:sz w:val=\"{halfPoints}\"/><w:szCs w:val=\"{halfPoints}\"/>");

        if (glow is { } g)
        {
            var rad = (long)Math.Round(glowSize * EmuPerPoint);
            rPr.Append($"<w14:glow w14:rad=\"{rad}\">{g.W14Xml(transparency: 60000)}</w14:glow>");
        }
        if (shadowKind != "none")
            rPr.Append(ShadowXml(shadowKind, shadowColor));
        if (reflection != null)
            rPr.Append(ReflectionXml(reflection));
        if (outline is { } o)
        {
            var owEmu = (long)Math.Round(outlineWidth * EmuPerPoint);
            rPr.Append($"<w14:textOutline w14:w=\"{owEmu}\" w14:cap=\"flat\" w14:cmpd=\"sng\" w14:algn=\"ctr\">"
                + $"<w14:solidFill>{o.W14Xml()}</w14:solidFill><w14:prstDash w14:val=\"solid\"/><w14:round/></w14:textOutline>");
        }
        if (fill == null)
            rPr.Append("<w14:textFill><w14:noFill/></w14:textFill>");
        else if (fill.Length == 1)
            rPr.Append($"<w14:textFill><w14:solidFill>{fill[0].W14Xml()}</w14:solidFill></w14:textFill>");
        else
        {
            rPr.Append("<w14:textFill><w14:gradFill><w14:gsLst>");
            for (var k = 0; k < fill.Length; k++)
                rPr.Append($"<w14:gs w14:pos=\"{k * 100000 / (fill.Length - 1)}\">{fill[k].W14Xml()}</w14:gs>");
            var ang60k = (long)gradientAngle * 60000;
            rPr.Append($"</w14:gsLst><w14:lin w14:ang=\"{ang60k}\" w14:scaled=\"0\"/></w14:gradFill></w14:textFill>");
        }
        if (bevel != null || depth > 0 || material != null)
        {
            var rig = lightRig ?? (material == "metal" ? "contrasting" : "threePt");
            var mat = material ?? "plastic";
            var extH = (long)Math.Round(depth * EmuPerPoint);
            var bevelW = (long)Math.Round(Math.Clamp(size * 0.08, 2.0, 5.0) * EmuPerPoint);
            var bevelH = (long)Math.Round(Math.Clamp(size * 0.055, 1.5, 3.5) * EmuPerPoint);
            rPr.Append($"<w14:scene3d><w14:camera w14:prst=\"orthographicFront\"/><w14:lightRig w14:rig=\"{rig}\" w14:dir=\"t\"><w14:rot w14:lat=\"0\" w14:lon=\"0\" w14:rev=\"0\"/></w14:lightRig></w14:scene3d>");
            rPr.Append($"<w14:props3d w14:extrusionH=\"{extH}\" w14:contourW=\"0\" w14:prstMaterial=\"{mat}\">");
            if (bevel != null)
                rPr.Append($"<w14:bevelT w14:w=\"{bevelW}\" w14:h=\"{bevelH}\" w14:prst=\"{bevel}\"/>");
            rPr.Append("</w14:props3d>");
        }

        // 13. Build WordprocessingShape text box (wps:wsp)
        var props = rPr.ToString();
        var text = new StringBuilder();
        foreach (var line in lines)
            text.Append($"<w:p><w:pPr><w:jc w:val=\"center\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/><w:rPr>{props}</w:rPr></w:pPr>")
                .Append($"<w:r><w:rPr>{props}</w:rPr><w:t xml:space=\"preserve\">{Escape(Clean(line))}</w:t></w:r></w:p>");
        var alt = Escape(settings.GetValueOrDefault("alt") ?? settings.GetValueOrDefault("description") ?? string.Join(" ", lines));
        var scene3d = tiltCamera != null
            ? $"<a:scene3d><a:camera prst=\"{tiltCamera}\"/><a:lightRig rig=\"{lightRig ?? (material == "metal" ? "contrasting" : "threePt")}\" dir=\"t\"/></a:scene3d>"
            : "";
        var fitElement = autoFit ? "<a:spAutoFit/>" : "<a:noAutofit/>";
        var run = $"<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
            + $"<wp:docPr id=\"1\" name=\"WordArt\" descr=\"{alt}\"/><wp:cNvGraphicFramePr/>"
            + "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/>"
            + $"<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>"
            + $"<wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx>"
            + "<wps:bodyPr rot=\"0\" vert=\"horz\" wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\" anchorCtr=\"0\">"
            + $"<a:prstTxWarp prst=\"{shape}\"><a:avLst/></a:prstTxWarp>{fitElement}{scene3d}</wps:bodyPr>"
            + "</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        var made = Markup.Placed(run, [], settings, place);
        return autoFit ? made with { Fit = true } : made;
    }

    /// <summary>Reads an existing WordArt drawing back as a lossless ```wordart block.</summary>
    public static string? Block(XElement element, DrawingFormatting? drawing = null)
    {
        var content = element.Descendants().FirstOrDefault(e => e.Name.LocalName == "txbxContent");
        if (content == null)
            return null;
        var lines = content.Elements().Where(e => e.Name.LocalName == "p")
            .Select(p => string.Concat(p.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value)).Trim())
            .Where(l => l.Length > 0).ToList();
        if (lines.Count == 0)
            return null;

        var settings = new List<string>();
        var bodyPr = element.Descendants().FirstOrDefault(e => e.Name.LocalName == "bodyPr");
        var warp = (string?)bodyPr?.Elements().FirstOrDefault(e => e.Name.LocalName == "prstTxWarp")?.Attribute("prst") ?? "textNoShape";
        settings.Add("shape=" + ShapeName(warp));

        var rPr = content.Descendants().FirstOrDefault(e => e.Name.LocalName == "r")?.Elements().FirstOrDefault(e => e.Name.LocalName == "rPr")
            ?? content.Descendants().FirstOrDefault(e => e.Name.LocalName == "pPr")?.Elements().FirstOrDefault(e => e.Name.LocalName == "rPr");
        XElement? Prop(string name) => rPr?.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        static string? Attr(XElement? e, string name = "val") => (string?)e?.Attributes().FirstOrDefault(a => a.Name.LocalName == name);

        if (Attr(Prop("sz")) is { } halfPts && double.TryParse(halfPts, NumberStyles.Float, CultureInfo.InvariantCulture, out var sz))
            settings.Add("size=" + (sz / 2).ToString("0.#", CultureInfo.InvariantCulture));
        if (Attr(Prop("rFonts"), "ascii") is { Length: > 0 } font)
            settings.Add("font=" + (font.Contains(' ', StringComparison.Ordinal) ? "\"" + font.Replace("\"", "''", StringComparison.Ordinal) + "\"" : font));

        // Fill (solid, gradient or noFill; supports both schemeClr and srgbClr)
        var textFill = Prop("textFill");
        if (textFill?.Elements().Any(e => e.Name.LocalName == "noFill") == true)
            settings.Add("fill=none");
        else
        {
            var stops = ReadColors(textFill).ToList();
            if (stops.Count == 0)
            {
                var wColor = Prop("color");
                if (Attr(wColor, "themeColor") is { Length: > 0 } tc)
                    stops.Add(MapWordThemeToScheme(tc));
                else if (Attr(wColor) is { Length: 6 } hex)
                    stops.Add("#" + hex.ToUpperInvariant());
            }
            if (stops.Count > 0)
                settings.Add("fill=" + string.Join(",", stops));
            if (stops.Count > 1 && textFill?.Descendants().FirstOrDefault(e => e.Name.LocalName == "lin") is { } lin
                && long.TryParse(Attr(lin, "ang"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var ang) && ang != 0)
                settings.Add("angle=" + Math.Round(ang / 60000.0).ToString(CultureInfo.InvariantCulture));
        }

        // Outline
        if (Prop("textOutline") is { } outline && outline.Elements().All(e => e.Name.LocalName != "noFill")
            && ReadColors(outline).FirstOrDefault() is { } outlineColor)
        {
            settings.Add("outline=" + outlineColor);
            if (long.TryParse(Attr(outline, "w"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var ow) && Math.Abs(ow - 12700) > 100)
                settings.Add("outline-width=" + (ow / EmuPerPoint).ToString("0.##", CultureInfo.InvariantCulture) + "pt");
        }

        // Glow
        if (Prop("glow") is { } glow && ReadColors(glow).FirstOrDefault() is { } glowColor)
        {
            settings.Add("glow=" + glowColor);
            if (long.TryParse(Attr(glow, "rad"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var rad) && Math.Abs(rad - 101600) > 500)
                settings.Add("glow-size=" + (rad / EmuPerPoint).ToString("0.#", CultureInfo.InvariantCulture) + "pt");
        }

        // Shadow
        var shadow = Prop("shadow");
        if (shadow == null)
            settings.Add("shadow=none");
        else
        {
            var sy = long.TryParse(Attr(shadow, "sy"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var syVal) ? syVal : 100000;
            var kx = long.TryParse(Attr(shadow, "kx"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var kxVal) ? kxVal : 0;
            var blur = long.TryParse(Attr(shadow, "blurRad"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var bVal) ? bVal : 0;
            if (sy != 100000 || kx != 0)
                settings.Add("shadow=perspective");
            else if (blur == 0)
                settings.Add("shadow=hard");
            else if (ReadColors(shadow).FirstOrDefault() is { } sc && sc is not ("#000000" or "tx1" or "dk1"))
                settings.Add("shadow=" + sc);
        }

        // Reflection
        if (Prop("reflection") is { } refl)
        {
            var endPos = long.TryParse(Attr(refl, "endPos"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var ep) ? ep : 45000;
            settings.Add("reflection=" + (endPos >= 75000 ? "full" : endPos >= 48000 ? "half" : "tight"));
        }

        // 3D bevel, depth & material
        if (Prop("props3d") is { } props3d)
        {
            if (props3d.Elements().FirstOrDefault(e => e.Name.LocalName == "bevelT") is { } bevelT
                && Attr(bevelT, "prst") is { Length: > 0 } bp)
                settings.Add("bevel=" + (BevelReverse.TryGetValue(bp, out var alias) ? alias : bp));
            if (long.TryParse(Attr(props3d, "extrusionH"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var extH) && extH > 0)
                settings.Add("depth=" + (extH / EmuPerPoint).ToString("0.#", CultureInfo.InvariantCulture) + "pt");
            if (Attr(props3d, "prstMaterial") is { Length: > 0 } mat && mat is not ("plastic" or "none"))
                settings.Add("material=" + mat);
        }

        // 3D text camera tilt on wps:bodyPr
        if (bodyPr?.Elements().FirstOrDefault(e => e.Name.LocalName == "scene3d")?
            .Elements().FirstOrDefault(e => e.Name.LocalName == "camera")?.Attribute("prst")?.Value is { Length: > 0 } cam
            && cam != "orthographicFront")
            settings.Add("tilt=" + (TiltReverse.TryGetValue(cam, out var ta) ? ta : cam));

        if (Prop("b") == null)
            settings.Add("bold=no");
        if (Prop("i") != null)
            settings.Add("italic=yes");

        if (drawing != null)
        {
            if (drawing.Width is { } w)
                settings.Add("width=" + (w / 72 * 2.54).ToString("0.#", CultureInfo.InvariantCulture) + "cm");
            if (drawing.Height is { } h)
                settings.Add("height=" + (h / 72 * 2.54).ToString("0.#", CultureInfo.InvariantCulture) + "cm");
            if (drawing.Wrap is "square" or "tight" or "through" && drawing.HorizontalAlign is "left" or "right")
                settings.Add("float=" + drawing.HorizontalAlign);
        }

        return "```wordart " + string.Join(" ", settings) + "\n" + string.Join("\n", lines) + "\n```";
    }

    static string ShadowXml(string kind, ColorSpec? color)
    {
        var c = color ?? new ColorSpec(null, "000000");
        return kind switch
        {
            "hard" => "<w14:shadow w14:blurRad=\"0\" w14:dist=\"25400\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\">"
                + c.W14Xml(transparency: color == null ? 45000 : null) + "</w14:shadow>",
            "perspective" => "<w14:shadow w14:blurRad=\"76200\" w14:dist=\"12700\" w14:dir=\"5400000\" w14:sx=\"100000\" w14:sy=\"-23000\" w14:kx=\"800400\" w14:ky=\"0\" w14:algn=\"bl\">"
                + c.W14Xml(transparency: 77000) + "</w14:shadow>",
            "color" => "<w14:shadow w14:blurRad=\"50800\" w14:dist=\"25400\" w14:dir=\"5400000\" w14:sx=\"100000\" w14:sy=\"100000\" w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\">"
                + c.W14Xml(transparency: 50000) + "</w14:shadow>",
            _ => "<w14:shadow w14:blurRad=\"38100\" w14:dist=\"38100\" w14:dir=\"2700000\" w14:sx=\"100000\" w14:sy=\"100000\" w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\">"
                + c.W14Xml(transparency: 60000) + "</w14:shadow>",
        };
    }

    static string ReflectionXml(string kind) => kind switch
    {
        "full" => "<w14:reflection w14:blurRad=\"6350\" w14:stA=\"55000\" w14:endA=\"300\" w14:endPos=\"90000\" w14:dist=\"0\" w14:dir=\"5400000\" w14:fadeDir=\"5400000\" w14:sy=\"-100000\" w14:algn=\"bl\"/>",
        "half" => "<w14:reflection w14:blurRad=\"6350\" w14:stA=\"55000\" w14:endA=\"300\" w14:endPos=\"55000\" w14:dist=\"0\" w14:dir=\"5400000\" w14:fadeDir=\"5400000\" w14:sy=\"-100000\" w14:algn=\"bl\"/>",
        _ => "<w14:reflection w14:blurRad=\"6350\" w14:stA=\"52000\" w14:endA=\"300\" w14:endPos=\"35000\" w14:dist=\"0\" w14:dir=\"5400000\" w14:fadeDir=\"5400000\" w14:sy=\"-100000\" w14:algn=\"bl\"/>",
    };

    static ColorSpec? ParseColor(string? given)
    {
        if (string.IsNullOrWhiteSpace(given))
            return null;
        var s = given.Trim();
        var body = ParseColorBase(s, out var tint, out var shade);
        return body is { } c ? c with { Tint = tint, Shade = shade } : null;
    }

    static ColorSpec? ParseColorBase(string s, out int? tint, out int? shade)
    {
        tint = null;
        shade = null;
        var colon = s.IndexOf(':');
        if (colon > 0)
        {
            var mod = s[(colon + 1)..].Trim();
            s = s[..colon].Trim();
            if (mod.StartsWith("tint=", StringComparison.OrdinalIgnoreCase)
                && int.TryParse(mod[5..], NumberStyles.Integer, CultureInfo.InvariantCulture, out var t))
                tint = Math.Clamp(t, 1, 100) * 1000;
            else if (mod.StartsWith("shade=", StringComparison.OrdinalIgnoreCase)
                && int.TryParse(mod[6..], NumberStyles.Integer, CultureInfo.InvariantCulture, out var sh))
                shade = Math.Clamp(sh, 1, 100) * 1000;
            else
                return null;
        }
        if (ThemeAliases.TryGetValue(s, out var scheme))
            return new ColorSpec(scheme, null);
        if (NamedColors.TryGetValue(s, out var named))
            return new ColorSpec(null, named);
        var hex = s.TrimStart('#');
        if (hex.Length == 3)
            hex = string.Concat(hex.Select(c => $"{c}{c}"));
        if (hex.Length == 6 && hex.All(Uri.IsHexDigit))
            return new ColorSpec(null, hex.ToUpperInvariant());
        return null;
    }

    static IEnumerable<string> ReadColors(XElement? container)
    {
        if (container == null)
            yield break;
        foreach (var c in container.Descendants())
        {
            string? label = null;
            if (c.Name.LocalName == "schemeClr"
                && (string?)c.Attributes().FirstOrDefault(a => a.Name.LocalName == "val") is { Length: > 0 } scheme)
                label = scheme;
            else if (c.Name.LocalName == "srgbClr"
                && (string?)c.Attributes().FirstOrDefault(a => a.Name.LocalName == "val") is { Length: 6 } hex)
                label = "#" + hex.ToUpperInvariant();
            if (label == null)
                continue;
            if (c.Elements().FirstOrDefault(e => e.Name.LocalName == "tint") is { } tintEl
                && long.TryParse((string?)tintEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var tv))
                label += ":tint=" + Math.Clamp((int)Math.Round(tv / 1000.0), 1, 100).ToString(CultureInfo.InvariantCulture);
            else if (c.Elements().FirstOrDefault(e => e.Name.LocalName == "shade") is { } shadeEl
                && long.TryParse((string?)shadeEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var sv))
                label += ":shade=" + Math.Clamp((int)Math.Round(sv / 1000.0), 1, 100).ToString(CultureInfo.InvariantCulture);
            yield return label;
        }
    }

    static (string? WordTheme, string FallbackHex) ThemeFallback(string scheme) => scheme switch
    {
        "tx1" or "dk1" => ("dark1", "000000"),
        "bg1" or "lt1" => ("light1", "FFFFFF"),
        "tx2" or "dk2" => ("dark2", "44546A"),
        "bg2" or "lt2" => ("light2", "E7E6E6"),
        "accent1" => ("accent1", "4472C4"),
        "accent2" => ("accent2", "ED7D31"),
        "accent3" => ("accent3", "A5A5A5"),
        "accent4" => ("accent4", "FFC000"),
        "accent5" => ("accent5", "5B9BD5"),
        "accent6" => ("accent6", "70AD47"),
        "hlink" => ("hyperlink", "0563C1"),
        "folHlink" => ("followedHyperlink", "954F72"),
        _ => (null, "4472C4"),
    };

    static string MapWordThemeToScheme(string wordTheme) => wordTheme switch
    {
        "dark1" => "tx1",
        "light1" => "bg1",
        "dark2" => "tx2",
        "light2" => "bg2",
        "hyperlink" => "hlink",
        "followedHyperlink" => "folHlink",
        _ => wordTheme,
    };

    static string Clean(string text) => string.Concat(text.Where(c => c == '\t' || c >= ' '));
    static string Escape(string text) => SecurityElement.Escape(text) ?? "";
}
