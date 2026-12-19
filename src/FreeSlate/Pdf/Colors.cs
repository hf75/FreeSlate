using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    string intent = "RelativeColorimetric";
    enum BlackPointMode { Default, On, Off }
    BlackPointMode blackPoint;
    bool CompensateIcc => blackPoint == BlackPointMode.On && intent != "AbsoluteColorimetric";

    static string RenderingIntent(string name) => name switch
    {
        "AbsoluteColorimetric" or "Perceptual" or "Saturation" => name,
        _ => "RelativeColorimetric"
    };

    // ISO 32000-2, 8.6.5.8-9. Rendering intent and BPC are properties of the
    // painting operation. Keep the samples selected by an earlier sc/SC so
    // ri/gs changes do not leave their already-converted preview RGB stale.
    void SetRendering(State s, string requested, object? compensation)
    {
        var mode = compensation switch
        {
            "ON" => BlackPointMode.On,
            "OFF" => BlackPointMode.Off,
            "Default" => BlackPointMode.Default,
            _ => s.BlackPoint
        };
        (intent, blackPoint) = (RenderingIntent(requested), mode);
        if (s.Intent == intent && s.BlackPoint == mode) return;
        (s.Intent, s.BlackPoint) = (intent, mode);
        var saved = colorResources;
        try
        {
            if (s.FillSource is { } fill)
            {
                colorResources = fill.Resources;
                SetColor(s, false, s.FillSpace, fill.Values, s.Pattern);
            }
            if (s.StrokeSource is { } stroke)
            {
                colorResources = stroke.Resources;
                SetColor(s, true, s.StrokeSpace, stroke.Values, s.StrokePattern);
            }
        }
        finally { colorResources = saved; }
    }

    readonly Dictionary<(Dict Profile, string Intent, bool Compensate), IccProfile?> profiles = [];
    IccProfile? Profile(Dict? profile)
    {
        if (profile == null) return null;
        var key = (profile, intent, CompensateIcc);
        // A change of ri may leave a profile without a forward table
        // for the new intent. The group's already selected colourants
        // still describe matching device samples without a conversion.
        if (profiles.TryGetValue(key, out var cached)) return cached ?? ancestors.Inherited(profile);
        try
        {
            if (profile.Stream != null)
                cached = IccProfile.Parse(file.Decode(profile), (int)file.Num(profile.Get("N")), intent, CompensateIcc);
        }
        catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or OverflowException) { }
        if (cached == null && ancestors.Inherited(profile) is { } inherited)
        {
            profiles[key] = null;
            return inherited;
        }
        if (cached == null) file.Warnings.Add("Unsupported ICC profile, using alternate space");
        if (cached?.EstimatedBlackPoint == true) file.Warnings.Add("Approximated CMYK black point without perceptual reverse transform");
        return profiles[key] = cached;
    }

    static uint Rgb(double r, double g, double b)
    {
        static uint Byte(double x) => (uint)Math.Round(Math.Clamp(x, 0, 1) * 255);
        return 0xff000000 | Byte(r) << 16 | Byte(g) << 8 | Byte(b);
    }

    string SpaceName(object? space) => ColorSpaceName(file, space);
    static string ColorSpaceName(PdfFile file, object? space) => file.PaintFamily(space);
    int Components(object? space) => CountComponents(file, space);
    static int CountComponents(PdfFile file, object? space) => ColorSpaceName(file, space) switch
    {
        "DeviceRGB" or "RGB" or "CalRGB" or "Lab" => 3,
        "DeviceCMYK" or "CMYK" => 4,
        "ICCBased" => (int)file.Num(file.Dictionary(file.Array(space).ElementAtOrDefault(1))?.Get("N"), 3),
        "DeviceN" => file.Array(file.Array(space).ElementAtOrDefault(1)).Length,
        _ => 1
    };

    // ISO 32000 8.6.6.5. Non-CMYK process components occur in native order,
    // whereas a CMYK process may supply a permuted subset of the four inks.
    // Cache the map so an image or mesh does not resolve its dictionary per pixel.
    sealed record ProcessMap(object Space, int[] Positions, string[]? Plates);
    readonly Dictionary<object?[], ProcessMap?> processMaps = [];

    ProcessMap? ProcessOf(object?[] list)
    {
        if (list.Length != 5) return null;
        if (processMaps.TryGetValue(list, out var saved)) return saved;
        processMaps[list] = null;
        var attributes = file.Dictionary(list[4]);
        if (file.Name(attributes?.Get("Subtype")) != "NChannel") return null;
        var process = file.Dictionary(attributes?.Get("Process"));
        // The four reserved names are process inks even when Process is
        // omitted. Table 71 allows a subset, with arbitrary slot order.
        object? space = process == null ? "DeviceCMYK" : file.Resolve(process.Get("ColorSpace"));
        if (space == null || SpaceName(space) is not ("DeviceGray" or "DeviceRGB" or "DeviceCMYK"
            or "CalGray" or "CalRGB" or "Lab" or "ICCBased")) return null;
        var names = file.Array(list[1]);
        int n = Components(space);
        if (n is not (1 or 3 or 4) || names.Length == 0 || names.Length > n ||
            n != 4 && names.Length != n) return null;
        var order = process == null ? ProcessPlates :
            file.Array(process.Get("Components")).Select(k => file.Name(k)).ToArray();
        if (order.Length != n) return null;
        var positions = new int[names.Length];
        var used = new HashSet<int>();
        for (int i = 0; i < names.Length; i++)
        {
            string name = file.Name(names[i]);
            int position = n == 4 ? Array.IndexOf(ProcessPlates, name) : -1;
            if (position < 0) position = Array.IndexOf(order, name);
            // A mixed space with spot inks needs the tint transform for the
            // RGB composite. Its individual spot plates remain in SourceInk.
            if (name.Length == 0 || position < 0 || !used.Add(position) || n != 4 && position != i) return null;
            positions[i] = position;
        }
        return processMaps[list] = new(space, positions, n == 4 ? positions.Select(p => ProcessPlates[p]).ToArray() : null);
    }

    static double[] ProcessSamples(ProcessMap process,double[] values)
    {
        if (process.Plates==null) return values;
        var cmyk=new double[4];
        for (int i=0;i<values.Length;i++) cmyk[process.Positions[i]]=values[i];
        return cmyk;
    }

    // Tint output is expressed in the alternate's domain. In particular
    // black and the process primaries must be clipped independently before
    // calculating the weighted gray value.
    double[] TintSamples(object? alternate,object? function,double[] values)
    {
        var mapped=Function(function,values);
        ClipSamples(alternate,mapped);
        return mapped;
    }

    double[]? PaletteSample(object?[] list, double index)
    {
        var table = file.Resolve(list[3]);
        byte[] palette = table is Dict d ? file.Decode(d) : table as byte[] ?? [];
        int n = Components(list[1]);
        if (n < 1) return null;
        if (n > PdfFile.MaxColorComponents) throw new NotSupportedException("PDF palette component limit.");
        int high = (int)Math.Clamp(file.Num(list[2]), 0, 255);
        int offset = (int)Math.Clamp(Math.Floor(index + 0.5), 0, high) * n;
        if (offset + n > palette.Length) return null;
        // Lookup bytes span the entire range of the base space (ISO 32000, 8.6.6.3).
        var param = file.Dictionary(file.Array(list[1]).ElementAtOrDefault(1));
        double[] range = SpaceName(list[1]) switch
        {
            "Lab" => [0, 100, .. Calibration("Lab", param).Range],
            "ICCBased" => file.Numbers(param?.Get("Range")),
            _ => []
        };
        var values = new double[n];
        for (int i = 0; i < n; i++)
        {
            double v = palette[offset + i] / 255.0;
            values[i] = range.Length == 2*n ? range[2*i] + v * (range[2*i+1] - range[2*i]) : v;
        }
        return values;
    }

    object IccAlternate(Dict? profile, int channels) =>
        file.Resolve(profile?.Get("Alternate")) ??
            (channels switch { 1 => "DeviceGray", 4 => "DeviceCMYK", _ => "DeviceRGB" });

    double[] AlternateSamples(object? alternate, double[] source)
    {
        // Keep the ICC components in the saved state. Another rendering
        // intent may select a usable table in the same profile.
        var samples = (double[])source.Clone();
        ClipSamples(alternate,samples);
        return samples;
    }

    uint Color(object? space, double[] v, int depth = 0, bool remap = true)
    {
        if (depth > 8) throw new InvalidDataException("Color space recursion.");
        if (alphaOnly) return InvisibleShade(space,remap) ? 0u : 0xff000000u;
        var name = SpaceName(space);
        if (remap && DeviceChannels(name) is > 0 and var count)
        {
            // Apply the default once. Its alternate may itself name the original device space.
            if (PaintSpace(count) is { } mapped) return Color(mapped, v, depth + 1, remap: false);
            if (OutputProfile(count) is { } output) return Proof(space,v,output.ToRgb(v),remap);
        }
        double a = v.ElementAtOrDefault(0), b = v.ElementAtOrDefault(1), c = v.ElementAtOrDefault(2);
        var list = file.Array(space);
        var arg = list.ElementAtOrDefault(1);
        var param = name == "DeviceCMYK" ? null : file.Dictionary(arg);
        switch (name)
        {
            case "RGB" or "DeviceRGB": return Proof(space,v,Rgb(a, b, c),remap);
            case "CMYK" or "DeviceCMYK":
                if (Device == null && maskDepth == 0 && ProofProfile?.Components != 4) file.Warnings.Add("DeviceCMYK converted without output profile");
                double k = 1 - Math.Clamp(v.ElementAtOrDefault(3), 0, 1);
                return Proof(space,v,Rgb(k - Math.Clamp(a, 0, 1), k - Math.Clamp(b, 0, 1), k - Math.Clamp(c, 0, 1)),remap);
            case "DeviceGray" or "G": return Proof(space,v,Rgb(a, a, a),remap);
            case "CalGray" or "CalRGB" or "Lab":
                var source = Calibration(name, param);
                if (name != "Lab" && blending?.Calibration is { } target && source.SameSpace(target))
                    return source.Gray ? Rgb(a, a, a) : Rgb(a, b, c);
                return Proof(space,v,source.Sample(a, b, c,
                    blackPoint != BlackPointMode.Off && intent != "AbsoluteColorimetric"),remap);
            case "I" or "Indexed" when list.Length >= 4:
                return PaletteSample(list, a) is { } values ? Color(arg, values, depth + 1, remap) : 0xff000000;
            case "ICCBased":
                if (Profile(param) is { } profile)
                    return Proof(space,v,profile.ToRgb(v, param?.Get("Range") is { } range ? file.Numbers(range) : null),remap);
                var alternate = IccAlternate(param,Components(space));
                return Color(alternate,AlternateSamples(alternate,v),depth+1,remap);
            case "Separation" or "DeviceN" when list.Length >= 4:
                if (name == "Separation")
                {
                    if (file.Name(arg) == "None") return 0;
                    if (file.Name(arg) == "All") return ToBlend(Rgb(1 - a, 1 - a, 1 - a));
                }
                else if (ProcessOf(list) is { } process && v.Length == process.Positions.Length)
                    return Color(process.Space,ProcessSamples(process,v),depth+1,remap);
                else if (file.Array(arg).All(x => file.Name(x) == "None")) return 0;
                else if (!Printing && maskDepth == 0 && blending?.Native == null && (UseInkMixingHints ||
                    file.Name(file.Dictionary(list.ElementAtOrDefault(4))?.Get("Subtype")) == "NChannel") &&
                    MixingPlan(list) is { } plan)
                    return MixInks(plan, v, depth);
                return Color(list[2],TintSamples(list[2],list[3],v),depth+1,remap);
            case "Pattern": return arg == null ? 0xff000000 : Color(arg, v, depth + 1, remap);
            default: file.Warnings.Add("Unknown color space"); return Rgb(a, a, a);
        }
    }

    (double X, double Y, double W, double H) Bounds(Matrix ctm)
    {
        var m = ctm.Invert();
        double w = page.Width, h = page.Height;
        double[] x = [0, m.A * w, m.C * h, m.A * w + m.C * h];
        double[] y = [0, m.B * w, m.D * h, m.B * w + m.D * h];
        return (m.E + x.Min(), m.F + y.Min(), x.Max() - x.Min(), y.Max() - y.Min());
    }

    void Pattern(State s, Dict pattern, VectorGeometry shape, Dict resources, Matrix initial)
    {
        var clipped = Clip(s with { Pattern = null }, [shape]);
        var ctm = initial.Then(MatrixOf(file.Numbers(pattern.Get("Matrix"))));
        if (file.Dictionary(pattern.Get("Shading")) is { } shading)
        {
            // 11.6.7. Evaluate the definition with the parent stream's
            // initial state. Apply the object's opacity and mask afterwards.
            List<VectorMark> members = [];
            var state = (s.PatternParent ?? s) with
            {
                Ctm = ctm, Output = members, Backdrop = clipped.Backdrop, Pattern = null, StrokePattern = null,
                FillAlpha = 1, StrokeAlpha = 1, Blend = "normal", Mask = null, MaskTransfer = null,
                Transfer = null, SelectedMask = s.SelectedMask, Knockout = true,
                SuppressTransfer = s.SuppressTransfer || s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal"
            };
            var previous = (intent, blackPoint);
            try
            {
                (intent,blackPoint) = (state.Intent,state.BlackPoint);
                if (file.Dictionary(pattern.Get("ExtGState")) is { } gs)
                {
                    var parameters = new Dict();
                    foreach (var key in new[] { "RI", "UseBlackPtComp", "SM", "BG", "BG2", "UCR", "UCR2",
                        "OP", "op", "OPM", "ca", "BM", "SMask", "AIS", "TR", "TR2", "HT", "HTO" })
                        if (gs.TryGetValue(key,out var value)) parameters[key] = value;
                    Extended(state,parameters,resources);
                }
                Shade(state,shading,pattern:true);
            }
            finally { (intent, blackPoint) = previous; }
            PaintPatternGroup(clipped,members);
            return;
        }
        double sx = file.Num(pattern.Get("XStep")), sy = file.Num(pattern.Get("YStep"));
        double dx = Math.Abs(sx), dy = Math.Abs(sy);
        if (dx == 0 || dy == 0 || file.Rectangle(pattern.Get("BBox")) is not [var a, var b, var c, var d]) return;
        if (Math.Abs(ctm.A * ctm.D - ctm.B * ctm.C) < 1e-12) return;
        double nx = Math.Max(1, Math.Ceiling((c - a) / dx)), ny = Math.Max(1, Math.Ceiling((d - b) / dy));
        if (!(nx * ny <= 4096)) throw new InvalidDataException("PDF pattern overlap limit.");
        var cell = new List<VectorMark>();
        var inverse = MatrixOf(file.Numbers(pattern.Get("Matrix"))).Invert();
        // 8.7.3.1. Install the graphics state from entry to the parent
        // stream. Later changes such as line width and dashes belong to
        // the painted path, not to the pattern cell. The colour of a
        // stencil comes from the actual scn/SCN operands at paint time.
        var parent = s.PatternParent ?? s;
        var initialCell = parent with
        {
            Pattern = null, StrokePattern = null, Output = cell, Backdrop = null, SelectedMask = s.SelectedMask,
            FillAlpha = 1, StrokeAlpha = 1, Blend = "normal", Mask = null, MaskTransfer = null, Transfer = null,
            Knockout = false, SuppressTransfer = s.SuppressTransfer || s.FillAlpha != 1 || s.Mask != null || s.Blend != "normal"
        };
        if (file.Num(pattern.Get("PaintType")) == 2)
        {
            initialCell.Fill = initialCell.Stroke = s.Fill;
            initialCell.FillInk = initialCell.StrokeInk = s.FillInk;
            initialCell.FillSource = initialCell.StrokeSource = blending?.Native == null ? null : s.FillSource;
            if (blending?.Native != null)
                initialCell.FillSpace = initialCell.StrokeSpace = s.FillSpace;
        }
        // A single cell is enough even when repeats overlap. The replay
        // device knows which adjacent copies enter the adjusted period.
        patternDepth++;
        try { Form(initialCell with { Ctm = inverse }, pattern, resources, kind: "Pattern", brush: s.Brush); }
        finally { patternDepth--; }
        var tile = new VectorTile(ctm, a, b, dx, dy, cell)
        {
            TilingType = (int)file.Num(pattern.Get("TilingType"), 1),
            CellWidth = c-a, CellHeight = d-b, ReverseX = sx < 0, ReverseY = sy < 0
        };
        if (!NeedsBackdrop(cell) || file.Validating)
        {
            PaintPatternGroup(clipped,[tile]);
            return;
        }
        // A non-Normal cell can see a different initial colour at every
        // occurrence. Evaluate those cells against the page in paint order.
        var placements = new List<VectorMark>();
        var scale = Math.Max(1,Device?.Dpi ?? ShadingDpi)/72d;
        var viewport = Matrix.Scale(scale,scale);
        var grid = VectorTileGrid.Fit(tile,viewport,true);
        var area = (0d,0d,page.Width*scale,page.Height*scale);
        patternDepth++;
        try
        {
            foreach (var placement in VectorTileGrid.Placements(tile,grid,viewport,area,remainingPatternCells))
            {
                if (--remainingPatternCells < 0) throw new InvalidDataException("PDF transparent pattern limit.");
                Device?.CheckCancellation();
                var instance = initialCell with
                {
                    Ctm = placement.Then(inverse), Output = placements, Backdrop = clipped.Backdrop
                };
                Form(instance,pattern,resources,kind:"Pattern",brush:s.Brush);
            }
        }
        finally { patternDepth--; }
        PaintPatternGroup(clipped,placements);
    }

    int remainingPatternCells = 65_536;

    void PaintPatternGroup(State state, List<VectorMark> members)
    {
        if (members.Count == 0) return;
        bool affected = state.FillAlpha != 1 || state.Mask != null || state.Blend != "normal" || state.Knockout;
        var group = new VectorGroup(members,Opacity:state.FillAlpha,Blend:state.Blend,Mask:state.Mask,
            Luminosity:state.Luminosity)
        {
            MaskTransfer = state.MaskTransfer,
            Backdrop = affected && NeedsBackdrop(members) ? Capture(state.Backdrop) : null
        };
        Emit(state with { Blend = "normal", Mask = null, Transfer = affected ? null : state.Transfer },group,container:true);
    }
}
