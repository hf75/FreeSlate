using System.Numerics;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // A native group owns its samples until the isolated boundary. Ordinary
    // display RGB, gray and calibrated groups can stay in the vector backends.
    sealed record ProcessSpace(object Space, int Count, Dict? Profile = null, IccProfile? Forward = null,
        BlendingSpace? Calibrated = null, bool Compensate = false)
    {
        public bool Subtractive => Count == 4;
        public Vector4 Sample(ReadOnlySpan<double> v)
        {
            static float Unit(double x) => (float)Math.Clamp(x,0,1);
            if (v.Length < Count) throw new InvalidDataException("Incomplete transparency group colour.");
            if (Count == 1) return new(new Vector3(Unit(v[0])),1);
            var first = new Vector3(Unit(v[0]),Unit(v[1]),Unit(v[2]));
            return Count == 3 ? new(first,1) : new(Vector3.One-first,1-Unit(v[3]));
        }

        public void Values(Vector4 c, Span<double> v)
        {
            if (Subtractive) c = Vector4.One-c;
            v[0] = c.X;
            if (Count == 1) return;
            v[1] = c.Y;
            v[2] = c.Z;
            if (Count == 4) v[3] = c.W;
        }

        public Vector4 DisplayInput(uint rgb)
        {
            if (Calibrated != null) return Lightness(Calibrated.Sample(rgb));
            float r = (rgb >> 16 & 255)/255f, g = (rgb >> 8 & 255)/255f, b = (rgb & 255)/255f;
            if (Count == 1) return new(new Vector3(.3f*r+.59f*g+.11f*b),1);
            if (Count == 3) return new(r,g,b,1);
            float max = Math.Max(r,Math.Max(g,b));
            return new(r+1-max,g+1-max,b+1-max,max);
        }

        public uint Display(Vector4 light, double[] buffer)
        {
            if (Calibrated?.Calibration is { } calibrated)
                return calibrated.Sample(light.X,light.Y,light.Z,Compensate);
            if (Forward == null)
            {
                float k = Subtractive ? 1-light.W : 0;
                return Rgb(light.X-k,light.Y-k,light.Z-k);
            }
            Values(light,buffer);
            return Forward.ToRgb(buffer);
        }

        public uint Luminosity(Vector4 light, double[] buffer)
        {
            double y;
            if (Calibrated?.Calibration is { } calibrated)
                y = calibrated.Illuminated(light.X,light.Y,light.Z).Y;
            else if (Forward == null)
            {
                // Both editions 11.5.3. Add black to the weighted ink sum
                // before clamping. Clamping three display channels first
                // would lose the contribution of any saturated component.
                y = .30*light.X+.59*light.Y+.11*light.Z-(Subtractive ? 1-light.W : 0);
            }
            else
            {
                Values(light,buffer);
                y = Forward.Pcs(buffer).Y;
            }
            return Rgb(y,y,y);
        }
    }

    static readonly ProcessSpace NativeCmyk = new("DeviceCMYK",4);
    static readonly ProcessSpace NativeRgb = new("DeviceRGB",3);
    static readonly ProcessSpace NativeGray = new("DeviceGray",1);
    readonly Dictionary<(Dict Profile,string Intent,bool Compensate),IccProfile?> groupDestinations = [];
    // Capture the conversion when the group is painted. A later replay
    // may run with a different intent, BPC, BG or UCR in the interpreter.
    sealed record ProcessBoundary(ProcessSpace Space, Func<Vector4,Vector4>? Convert);
    readonly Dictionary<List<VectorMark>,ProcessBoundary> processGroups = [];
    readonly Dictionary<VectorGeometry,(NativePaint Fill,NativePaint Stroke)> processPaints =
        new(ReferenceEqualityComparer.Instance);
    readonly record struct NativePaint(Vector4 Color, byte Keep = 0);
    readonly record struct ProcessPixels(int Width, int Height, byte[] Rgba, byte[]? Black);
    readonly Dictionary<byte[],ProcessPixels> processImages = [];
    long processBytes = 256L << 20;
    long compositeWork = 500_000_000;
    int groupDepth;

    void CompositeCost(long cost)
    {
        if (cost < 0 || (compositeWork -= cost) < 0)
            throw new InvalidDataException("PDF component compositing work limit.");
    }

    void CompositeBytes(long count)
    {
        if (count < 0 || (processBytes -= count) < 0)
            throw new InvalidDataException("PDF transparency component storage limit.");
    }

    IccProfile? GroupDestination(ProcessSpace target)
    {
        if (target.Profile == null) return null;
        var key = (target.Profile,intent,CompensateIcc);
        if (groupDestinations.TryGetValue(key,out var stored)) return stored;
        if (groupDestinations.Count >= 128) throw new InvalidDataException("PDF group profile limit.");
        var result = IccProfile.Parse(file.Decode(target.Profile),target.Count,intent,CompensateIcc,destination:true);
        if (result == null)
            file.Warnings.Add("ICC blending profile has no usable destination transform. Converted incoming colours through its device alternate.");
        return groupDestinations[key] = result;
    }

    static Vector4 ClipComponents(Vector4 v) => Vector4.Clamp(v,Vector4.Zero,Vector4.One);

    // Direct identification has priority over a round trip through XYZ.
    // The RGB alternate remains useful for a missing destination transform.
    Vector4 ProcessSample(ProcessSpace target, object? space, double[]? source, uint rgb,
        State? state = null, bool remap = true, int depth = 0)
    {
        if (depth > 8) throw new InvalidDataException("Recursive blending space.");
        string name = SpaceName(space);
        if (source != null && remap && DeviceChannels(name) is > 0 and var channels &&
            PaintSpace(channels) is { } mapped)
            return ProcessSample(target,mapped,source,rgb,state,false,depth+1);
        if (source != null && name is "I" or "Indexed" && file.Array(space) is { Length: >= 4 } table &&
            PaletteSample(table,source.FirstOrDefault()) is { } palette)
            return ProcessSample(target,table[1],palette,rgb,state,remap,depth+1);
        if (source != null && name == "ICCBased")
        {
            var profile = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
            if (Profile(profile) == null)
            {
                var alternate = IccAlternate(profile,source.Length);
                return ProcessSample(target,alternate,AlternateSamples(alternate,source),rgb,state,remap,depth+1);
            }
        }
        if (source != null && name == "Pattern" && file.Array(space) is [_,var underlying])
            return ProcessSample(target,underlying,source,rgb,state,remap,depth+1);
        if (target == NativeSpot) return SpotSample(space,source);
        if (source != null && name is "Separation" or "DeviceN" && file.Array(space) is [_,var id,var alt,var fn,..])
        {
            if (name == "Separation" && file.Name(id) == "All")
                return new Vector4((float)(1-Math.Clamp(source[0],0,1)));
            // 11.7.2. A CMYK ICC blending group has real process
            // colourants even on a display without physical separations.
            if (target.Profile != null && ProcessProfile(target) && maskDepth == 0)
            {
                string[] process = name == "Separation" ? [file.Name(id)] : file.Array(id).Select(v=>file.Name(v)).ToArray();
                if (process.Length > 0 && process.All(n=>ProcessPlates.Contains(n) || n == "None"))
                {
                    var sample = Vector4.One;
                    for (int i = 0; i < Math.Min(process.Length,source.Length); i++)
                        if (Array.IndexOf(ProcessPlates,process[i]) is >= 0 and var j)
                            sample[j] = (float)(1-Math.Clamp(source[i],0,1));
                    return sample;
                }
            }
            if (Device is { Process: true } && maskDepth == 0 && space != null)
            {
                var map = InkMap(space);
                if (map.Native && (map.KeepProcess == 15 || ProcessProfile(target)))
                {
                    // A real spot leaves process components at paper. A named
                    // process ink in a nonmatching space uses the alternate below.
                    var sample = Vector4.One;
                    for (int i = 0; i < 4; i++)
                        if ((uint)map.Channels[i] < source.Length)
                            sample[i] = (float)(1-Math.Clamp(source[map.Channels[i]],0,1));

                    Vector4 Convert(object? model, double[] components) =>
                        ProcessSample(target,model,components,Color(model,components,depth+1,remap),state,remap,depth+1);

                    if (map.ProcessSlots.Length > 0 && map.ProcessSpace != null)
                    {
                        // NChannel describes a real Gray/RGB process separately
                        // from the spot tints. Use that process before blending.
                        double[] process = new double[map.ProcessSlots.Length];
                        for (int i = 0; i < process.Length; i++)
                        {
                            int pos = map.ProcessSlots[i];
                            if ((uint)pos >= source.Length) throw new InvalidDataException("Missing process sample.");
                            process[i] = source[pos];
                        }
                        sample *= Convert(map.ProcessSpace,process);
                    }
                    // Apply only the individual substitutes for unavailable
                    // NChannel colorants, using the same light product as
                    // PrintNamed. Other DeviceN spaces fall back as a unit.
                    CompositeCost(map.Missing.Count);
                    foreach (var missing in map.Missing)
                    {
                        if ((uint)missing.Slot >= source.Length) throw new InvalidDataException("Missing spot sample.");
                        sample *= Convert(missing.Space,TintSamples(missing.Space,missing.Tint,[source[missing.Slot]]));
                    }
                    return sample;
                }
            }
            // Spots are never available in a luminosity mask. On RGB preview
            // the alternate is a process colour in the group's own space.
            if (target==NativeGray && name=="DeviceN" && ProcessOf(file.Array(space)) is { } plane &&
                plane.Positions.Length==source.Length)
                return ProcessSample(target,plane.Space,ProcessSamples(plane,source),rgb,state,remap,depth+1);
            var values = TintSamples(alt,fn,source);
            return ProcessSample(target,alt,values,Color(alt,values,depth+1,remap),state,remap,depth+1);
        }

        if (source != null && target.Profile != null && name == "ICCBased" &&
            SameCalibration(file.Dictionary(file.Array(space).ElementAtOrDefault(1)),target.Profile))
            return target.Sample(source);
        if (target.Calibrated?.Calibration is { } calibrated)
        {
            if (source != null && name is "CalGray" or "CalRGB" &&
                calibrated.SameSpace(Calibration(name,file.Dictionary(file.Array(space).ElementAtOrDefault(1)))))
                return target.Sample(source);
            return target.DisplayInput(rgb);
        }
        if (target.Profile == null && source != null)
        {
            if (target == NativeCmyk && name is "DeviceRGB" or "RGB" &&
                source is [var red,var green,var blue] && OutputProfile(3) == null)
                return SeparateRgb(new((float)red,(float)green,(float)blue,1),state?.BlackGeneration,state?.UndercolorRemoval);
            if (target == NativeGray && NativeLightness(name,source) is { } y)
                return new(new Vector3((float)y),1);
            if (source.Length == target.Count && (target.Count == DeviceChannels(name) ||
                name == "ICCBased" && maskDepth == 0 && TargetCalibration(space,Device?.Profile)))
                return target.Sample(source);
            if (target.Subtractive && name is "DeviceGray" or "G" && source is [var gray])
                return new(1,1,1,(float)Math.Clamp(gray,0,1));
        }
        // The inverse is only needed to paint into a *different* profile.
        if (target.Profile != null && GroupDestination(target) is { } reverse)
        {
            var pcs = source == null ? IccProfile.SrgbPcs((rgb>>16&255)/255d,(rgb>>8&255)/255d,(rgb&255)/255d) :
                Connection(space,source,rgb,remap);
            Span<double> result = stackalloc double[4];
            reverse.FromPcs(pcs,result);
            return target.Sample(result);
        }
        return target.DisplayInput(rgb);
    }

    NativePaint ProcessPaint(State s, bool stroke, uint rgb)
    {
        var target = blending!.Native!;
        var source = stroke ? s.StrokeSource : s.FillSource;
        var space = stroke ? s.StrokeSpace : s.FillSpace;
        var saved = colorResources;
        try
        {
            if (source.HasValue) colorResources = source.Value.Resources;
            Vector4 light = ProcessSample(target,space,source?.Values,rgb,s);
            byte keep = RetainedPlates(target,space,stroke ? s.StrokeOverprint : s.FillOverprint,
                s.NonzeroOverprint ? source?.Values : null);
            return new(light,keep);
        }
        finally { colorResources = saved; }
    }

    void PreservePaint(State s, VectorPath path)
    {
        if (blending?.Native == null) return;
        var fill = path.Fill is uint f ? ProcessPaint(s,false,f) : default;
        var stroke = path.Stroke is { } pen ? ProcessPaint(s,true,pen.Color) : default;
        processPaints[path.Shape] = (fill,stroke);
    }

    void PreservePixels(byte[] data, int width, int height, byte[] rgba, byte[]? extra)
    {
        if (groupDepth == 0 && blending?.Native == null) return;
        CompositeBytes(rgba.LongLength+(extra?.LongLength ?? 0));
        processImages[data] = new(width,height,rgba,extra);
    }

    // Store colour channels and alpha separately for interpolation and masks.
    // These samples belong to the interpreter and never enter an exported PNG
    // until the isolated boundary has converted them to its parent's space.
    static uint Packed(Vector4 light)
    {
        static uint Byte(float v) => (uint)Math.Round(Math.Clamp(v,0,1)*255);
        return (Byte(light.W)<<24) | (Byte(light.X)<<16) | (Byte(light.Y)<<8) | Byte(light.Z);
    }

    static Vector4 Lightness(uint rgb) => new((rgb>>16&255)/255f,(rgb>>8&255)/255f,(rgb&255)/255f,1);
}
