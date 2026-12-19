using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Keep source inks through q/Q, forms and text. An RGB triplet cannot tell
    // process black apart from an equal mixture of the other three inks.
    static readonly string[] ProcessPlates = ["Cyan", "Magenta", "Yellow", "Black"];
    static readonly Ink DefaultBlack = new(ProcessPlates, [0, 0, 0, 1], false);
    sealed record Ink(string[] Names, double[] Tints, bool DeviceCmyk, uint[]? SpotColors = null);
    readonly record struct PaintInks(Ink? Fill, Ink? Stroke, bool OverFill, bool OverStroke, bool Nonzero);
    readonly Dictionary<VectorGeometry, PaintInks> painted = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<VectorMark, bool> composites = new(ReferenceEqualityComparer.Instance);
    readonly HashSet<string> plates = new(ProcessPlates, StringComparer.Ordinal);
    bool overprinting, partialOverprint, tooManyPlates;

    void SetColor(State s, bool stroke, object? space, double[] values, Dict? pattern)
    {
        if (file.Validating) CheckColorSpace(space);
        ClipSamples(space,values);
        uint color = Color(space, values);
        var ink = maskDepth == 0 ? SourceInk(space, values, color) : null;
        if (stroke) s.StrokeSource = (values, colorResources);
        else s.FillSource = (values, colorResources);
        if (stroke) (s.StrokeSpace, s.Stroke, s.StrokeInk, s.StrokePattern) = (space, color, ink, pattern);
        else (s.FillSpace, s.Fill, s.FillInk, s.Pattern) = (space, color, ink, pattern);
    }

    Ink? SourceInk(object? space, double[] values, uint color, bool indexed = false)
    {
        var name = SpaceName(space);
        if (name is "I" or "Indexed" && !indexed && file.Array(space) is { Length: >= 4 } table &&
            PaletteSample(table, values.FirstOrDefault()) is { } sample)
            return SourceInk(table[1], sample, color, indexed: true);
        if (name is "DeviceCMYK" or "CMYK" && values.Length == 4 && DefaultSpace(4) == null && OutputProfile(4) == null)
            return new(ProcessPlates, values, !indexed);
        if (name is "DeviceGray" or "G" && values.Length == 1 && DefaultSpace(1) == null && OutputProfile(1) == null)
            return new(ProcessPlates, [0, 0, 0, 1 - values[0]], false);
        if (name is not ("Separation" or "DeviceN") || color == 0 || values.Length < 1) return null;
        if (values.Length > 32)
        {
            // The alternate colour is usable, but the plate preview cannot
            // represent this many inks. Report an approximation on overprint.
            tooManyPlates = true;
            return null;
        }
        var list = file.Array(space);
        if (list.Length < 4) return null;
        if (name == "DeviceN" && ProcessOf(list) is { } process && process.Positions.Length == values.Length)
        {
            if (process.Plates == null) return null;
            return new(process.Plates, values, false, new uint[values.Length]);
        }
        string[] names = name == "Separation" ? [file.Name(list[1])] : file.Array(list[1]).Select(x => file.Name(x)).ToArray();
        if (names.Length != values.Length) return null;
        var spots = new uint[names.Length];
        var colorants = file.Dictionary(file.Dictionary(list.ElementAtOrDefault(4))?.Get("Colorants"));
        for (int i = 0; i < names.Length; i++)
        {
            if (names[i] is "None" or "All" || ProcessPlates.Contains(names[i])) continue;
            if (names.Length == 1) spots[i] = color;
            else if (colorants?.Get(names[i]) is { } separation && SpaceName(separation) == "Separation")
                spots[i] = Color(separation, [values[i]]);
            else
            {
                // Estimate the appearance of an individual ink in a DeviceN
                // mixture by evaluating its alternate with all other tints off.
                var single = new double[names.Length];
                single[i] = values[i];
                spots[i] = Color(list[2], Function(list[3], single));
            }
        }
        return new(names, values, false, spots);
    }

    void EmitPaint(State s, VectorPath path)
    {
        if (checkInk!=null)
        {
            if (path.Fill!=null && s.FillAlpha>0) CheckPlatePaint(s.FillSpace,s.FillSource?.Values);
            if (path.Stroke!=null && s.StrokeAlpha>0) CheckPlatePaint(s.StrokeSpace,s.StrokeSource?.Values);
        }
        if (Printing) { PrintPath(s, path); return; }
        PreservePaint(s,path);
        if (s.Transfer != null && path is { Fill: not null, Stroke: not null } &&
            (s.FillAlpha == 1) != (s.StrokeAlpha == 1) && s.Mask == null && s.Blend == "normal" && !s.SuppressTransfer)
        {
            var fillOnly = path with { Stroke = null };
            var strokeOnly = path with { Fill = null, Text = null };
            if (s.FillAlpha == 1 && !s.AlphaIsShape)
            {
                var separated = KnockOut([fillOnly, strokeOnly]);
                for (int i = 0; i+1 < separated.Count; i++)
                    separated[i] = new VectorGroup([separated[i]]) { Transfer = s.Transfer };
                Emit(s with { Transfer = null }, new VectorGroup(separated));
            }
            else
            {
                Emit(s, fillOnly);
                Emit(s, strokeOnly);
            }
        }
        else Emit(s, path);
        if (blending?.Native != null || maskDepth > 0) return;
        bool fill = path.Fill != null && s.FillOverprint, stroke = path.Stroke != null && s.StrokeOverprint;
        static Ink? Source(Ink? ink, object? space, uint color) =>
            ink ?? (space is "DeviceGray" && color == 0xff000000 ? DefaultBlack : null);
        var inks = new PaintInks(path.Fill != null ? Source(s.FillInk, s.FillSpace, s.Fill) : null,
            path.Stroke != null ? Source(s.StrokeInk, s.StrokeSpace, s.Stroke) : null,
            fill, stroke, s.NonzeroOverprint);
        overprinting |= fill || stroke;
        if (!fill && !stroke && inks.Fill == null && inks.Stroke == null) return;
        if (tooManyPlates || painted.Count >= 100_000) { tooManyPlates = true; return; }
        void Register(Ink? ink, bool op)
        {
            if (ink == null) return;
            if (op && (ink.SpotColors != null || ink.DeviceCmyk && s.NonzeroOverprint)) partialOverprint = true;
            if (ink.SpotColors == null) return;
            foreach (var name in ink.Names)
                if (name is not ("All" or "None")) plates.Add(name);
            if (plates.Count > 16) tooManyPlates = true;
        }
        Register(inks.Fill, fill);
        Register(inks.Stroke, stroke);
        painted[path.Shape] = inks;
    }

    // Computed colours and image samples are exempt from nonzero overprint.
    // Preserve the existing raster, gradient, clip and mask as a single unit.
    void EmitComposite(State s, VectorMark mark, object? space = null, bool masked = false, bool unmarked = false)
    {
        if (Printing)
        {
            int region = Region(s, false, space, masked);
            mark = mark with { DeviceRegion = (region, region) };
            Emit(s,unmarked ? Device!.Unmarked(mark) : mark);
            return;
        }
        if (Selection != null && !Selection.Paint && !s.SelectedMask) return;
        Emit(masked ? s with { Transfer = null } : s, mark);
        if (blending?.Native != null || maskDepth > 0) return;
        overprinting |= s.FillOverprint;
        if (composites.Count >= 100_000) tooManyPlates = true;
        else composites[s.Output[^1]] = s.FillOverprint;
    }

    static class CompositeFilters
    {
        static readonly byte[] Identity = Enumerable.Range(0, 256).Select(i => (byte)i).ToArray();
        static readonly byte[] White = Enumerable.Repeat((byte)255, 256).ToArray();
        static readonly VectorTransfer Cyan = new(Identity, White, White);
        static readonly VectorTransfer Magenta = new(White, Identity, White);
        static readonly VectorTransfer Yellow = new(White, White, Identity);
        static readonly VectorTransfer Knockout = new(White, White, White);
        public static VectorTransfer Channel(string plate) => plate switch
        {
            "Cyan" => Cyan, "Magenta" => Magenta, "Yellow" => Yellow, _ => Knockout
        };
    }

    // A missing component is cleared on knockout and left untouched on
    // overprint. OPM 1 additionally omits zero *DeviceCMYK* components only.
    static uint? PlateColor(uint? sample, string plate, Ink? ink, bool op, bool nonzero)
    {
        if (sample is not uint rgba || rgba >> 24 == 0) return null;
        uint alpha = rgba & 0xff000000, white = alpha | 0xffffff;
        if (ink == null)
            return plate switch
            {
                "Cyan" => rgba | 0x00ffff, "Magenta" => rgba | 0xff00ff, "Yellow" => rgba | 0xffff00,
                "Black" => white, _ => op ? null : white
            };
        int i = Array.IndexOf(ink.Names, plate);
        if (i < 0) i = Array.IndexOf(ink.Names, "All");
        if (i < 0) return op ? null : white;
        double tint = Math.Clamp(ink.Tints[i], 0, 1);
        if (tint == 0) return op && nonzero && ink.DeviceCmyk ? null : white;
        uint gray = (uint)Math.Round((1 - tint) * 255) * 0x010101;
        return alpha | (plate switch
        {
            "Cyan" => gray | 0x00ffff, "Magenta" => gray | 0xff00ff, "Yellow" => gray | 0xffff00,
            "Black" => gray, _ => ink.Names[i] == "All" ? gray : ink.SpotColors![i] & 0xffffff
        });
    }

    void PreviewOverprint(VectorCanvas canvas, bool knockout)
    {
        if (!overprinting || !partialOverprint && plates.Count == 4 && !tooManyPlates) return;
        bool CanSeparate(List<VectorMark> marks)
        {
            foreach (var mark in marks)
            {
                if (composites.ContainsKey(mark) && mark is not VectorGroup { Blend: not "normal" }) continue;
                switch (mark)
                {
                    case VectorPath { Gradient: null } or VectorLink: break;
                    case VectorGroup { Blend: "normal", Transfer: null, Backdrop: null } g
                        when CanSeparate(g.Children): break;
                    default: return false;
                }
            }
            return true;
        }

        var cost = ValidateScene(canvas);
        if (knockout || tooManyPlates || cost.Levels > 192 || cost.Operations * plates.Count > 500_000 ||
            cost.Data * plates.Count > 4L * PdfFile.Limit || !CanSeparate(canvas.Marks))
        {
            file.Warnings.Add("Overprint approximated on complex page");
            ApproximateOverprint(canvas.Marks, 0);
            return;
        }

        var labels = new HashSet<VectorGeometry>(ReferenceEqualityComparer.Instance);
        List<VectorMark> Separate(List<VectorMark> marks, string plate)
        {
            var result = new List<VectorMark>();
            foreach (var mark in marks)
            {
                if (composites.TryGetValue(mark, out bool op))
                {
                    if (!op || ProcessPlates.Contains(plate))
                        result.Add(new VectorGroup([mark]) { Transfer = CompositeFilters.Channel(plate) });
                    continue;
                }
                switch (mark)
                {
                    case VectorPath path:
                        painted.TryGetValue(path.Shape, out var p);
                        var fill = PlateColor(path.Fill, plate, p.Fill, p.OverFill, p.Nonzero);
                        var stroke = PlateColor(path.Stroke?.Color, plate, p.Stroke, p.OverStroke, p.Nonzero);
                        if (fill == null && stroke == null) break;
                        var label = path.Text == null || labels.Add(path.Shape) ? path.Text : "";
                        result.Add(path with { Fill = fill, Text = label,
                            Stroke = stroke is uint c ? path.Stroke! with { Color = c } : null });
                        break;
                    case VectorGroup g:
                        var children = Separate(g.Children, plate);
                        if (children.Count > 0) result.Add(g with { Children = children });
                        break;
                    case VectorLink when plate == "Cyan": result.Add(mark); break;
                }
            }
            return result;
        }

        // A plate is a normal source-over layer, so a second tint replaces
        // the first tint of the same ink. Multiply only *between* plates.
        var layers = new List<VectorMark>();
        foreach (var plate in plates)
        {
            var layer = Separate(canvas.Marks, plate);
            if (layer.Count != 0) layers.Add(new VectorGroup(layer, Blend: "multiply", Isolate: true));
        }
        canvas.Marks.Clear();
        canvas.Marks.AddRange(layers);
    }

    void ApproximateOverprint(List<VectorMark> marks, int depth)
    {
        if (depth > 192) return;
        for (int i = 0; i < marks.Count; i++)
        {
            if (marks[i] is VectorGroup g) ApproximateOverprint(g.Children, depth + 1);
            if (marks[i] is not VectorPath path || !painted.TryGetValue(path.Shape, out var p)) continue;
            bool Partial(Ink? ink) => ink != null && (ink.SpotColors != null ||
                ink.DeviceCmyk && p.Nonzero && ink.Tints.Any(t => t <= 0));
            bool f = p.OverFill && Partial(p.Fill), s = p.OverStroke && Partial(p.Stroke);
            if (!f && !s) continue;
            if (path.Fill == null || path.Stroke == null || f == s)
                marks[i] = new VectorGroup([path], Blend: "multiply");
            else
            {
                var fill = path with { Stroke = null };
                var stroke = path with { Fill = null, Text = null };
                marks[i] = new VectorGroup([f ? new VectorGroup([fill], Blend: "multiply") : fill,
                    s ? new VectorGroup([stroke], Blend: "multiply") : stroke]);
            }
        }
    }
}
