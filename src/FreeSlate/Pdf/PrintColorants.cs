using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    internal PrintDevice? Device { get; init; }
    bool Printing => Device != null && maskDepth == 0 && groupDepth == 0 && blending?.Native == null;
    // ISO 32000, 11.7.4.2. A named spot passes through every process
    // conversion. Only separable, white-preserving modes apply to its tint.
    string PlateBlend(string mode)
    {
        if (!Printing && blending?.Native != NativeSpot) return mode;
        if (mode is "hue" or "saturation" or "color" or "luminosity" && Device!.Process)
        {
            Device.NeedsReplay = true;
            Device.NativePage = true;
        }
        return Device is { Process: false, Monochrome: false } &&
            mode is "difference" or "exclusion" or "hue" or "saturation" or "color" or "luminosity" ? "normal" : mode;
    }

    sealed record MissingInk(int Slot, object? Space, object? Tint);
    sealed record ColorantMap(int Slot, bool Native, Dict? DotGain, bool Invisible, object? ProcessSpace,
        int[] ProcessSlots, List<MissingInk> Missing, byte KeepProcess, int[] Channels);
    readonly Dictionary<object, ColorantMap> colorantMaps = [];

    ColorantMap InkMap(object space)
    {
        if (colorantMaps.TryGetValue(space, out var saved)) return saved;
        var list = file.Array(space);
        var name = SpaceName(space);
        string[] inks = name == "Separation" ? [file.Name(list.ElementAtOrDefault(1))] :
            file.Array(list.ElementAtOrDefault(1)).Select(v => file.Name(v)).ToArray();
        if (inks.Length is 0 or > PdfFile.MaxColorComponents) throw new InvalidDataException("Invalid number of print colorants.");
        int slot = -1;
        byte keep = 15;
        int[] channels = [-1,-1,-1,-1];
        bool native = true;
        var attributes = file.Dictionary(list.ElementAtOrDefault(4));
        bool nChannel = file.Name(attributes?.Get("Subtype")) == "NChannel";
        var definitions = file.Dictionary(attributes?.Get("Colorants"));
        var process = file.Dictionary(attributes?.Get("Process"));
        object? model = file.Resolve(process?.Get("ColorSpace"));
        var labels = file.Array(process?.Get("Components")).Select(k => file.Name(k)).ToArray();
        if (labels.Length is not (1 or 3 or 4)) labels = [];
        int[] processSlots = nChannel && labels.Length is 1 or 3 && Components(model) == labels.Length
            ? labels.Select(k => Array.IndexOf(inks, k)).ToArray() : [];
        if (processSlots.Any(i => i < 0)) native = false;
        List<MissingInk> missing = [];
        for (int i = 0; i < inks.Length; i++)
        {
            string ink = inks[i];
            if (ink == "None") continue;
            int pos = ProcessPlates.Contains(ink) ? -1 : Array.IndexOf(labels, ink);
            if (pos >= 0)
            {
                if (labels.Length == 4 && pos < 4) ink = ProcessPlates[pos];
                else if (processSlots.Length != 0) continue;
                else native = false;
            }
            if (ink != "All" && pos < 0 && !ProcessPlates.Contains(ink))
            {
                if (Device!.AvailableSpots != null && !Device.AvailableSpots.Contains(ink))
                {
                    if (nChannel && file.Array(definitions?.Get(ink)) is [var kind, var id, var alternate, var tint] &&
                        file.Name(kind) == "Separation" && file.Name(id) == ink)
                        missing.Add(new(i, alternate, tint));
                    else native = false;
                    continue;
                }
                Device.Named.Add(ink);
            }
            if (ink == "All") keep = 0;
            else if (Array.IndexOf(ProcessPlates,ink) is >= 0 and var channel)
            {
                channels[channel] = i;
                keep = (byte)(keep & ~(1<<channel));
            }
            if (ink == Device!.Colorant || ink == "All") slot = i;
        }
        var hints = file.Dictionary(attributes?.Get("MixingHints"));
        var gains = file.Dictionary(hints?.Get("DotGain"));
        bool profiled = Device!.Process && (SpaceName(model) == "ICCBased" || OutputProfile(4) != null || Device.Profile != null);
        Dict? gain = slot < 0 || profiled ? null : file.Dictionary(gains?.Get(inks[slot]) ?? gains?.Get("Default"));
        if (colorantMaps.Count >= 65_536) throw new InvalidDataException("Print colour space limit.");
        return colorantMaps[space] = new(slot, native, gain, inks.All(n => n == "None"), model, processSlots, missing, keep, channels);
    }

    uint PrintNamed(State state, object space, double[] values, uint rgba, bool over, int depth,bool remap)
    {
        var map = InkMap(space);
        if (map.Invisible) return 0;
        var output = Device!;
        uint Convert(object? model, double[] components)
        {
            uint rgb = Color(model,components,depth+1,remap);
            return PrintColor(state,model,components,rgb,over,depth:depth+1,remap:remap);
        }
        // A regular DeviceN falls back as one unit. In an NChannel space the
        // process set and each unavailable spot use their individual definitions.
        if (!map.Native && file.Array(space) is [_, _, var alternate, var function, ..])
            return Convert(alternate,TintSamples(alternate,function,values));
        double amount = 0;
        bool painted = map.Slot >= 0;
        if (painted)
        {
            if (map.Slot >= values.Length) throw new InvalidDataException("Missing plate tint.");
            amount = Math.Clamp(values[map.Slot], 0, 1);
            if (output.SimulateDotGain && map.DotGain != null) amount = DeviceFunction(map.DotGain, amount);
        }
        if (output.Process)
        {
            void Overlay(uint contribution)
            {
                if ((contribution >> 24) == 0) return;
                painted = true;
                amount = 1 - (1-amount)*(contribution&255)/255d;
            }
            if (map.ProcessSlots.Length > 0)
            {
                var samples = new double[map.ProcessSlots.Length];
                for (int j = 0; j < samples.Length; j++)
                {
                    if ((uint)map.ProcessSlots[j] >= values.Length) throw new InvalidDataException("Missing process sample.");
                    samples[j] = values[map.ProcessSlots[j]];
                }
                Overlay(Convert(map.ProcessSpace, samples));
            }
            foreach (var missing in map.Missing)
            {
                if (missing.Slot >= values.Length) throw new InvalidDataException("Missing spot sample.");
                Overlay(Convert(missing.Space,TintSamples(missing.Space,missing.Tint,[values[missing.Slot]])));
            }
        }
        return !painted && over ? 0 : Light(rgba, amount);
    }

    static uint Light(uint color, double ink)
    {
        uint light = (uint)Math.Round(Math.Clamp(1-ink, 0, 1)*255);
        return (color & 0xff000000) | light*0x010101;
    }

    double DeviceFunction(Dict? entry, double value, double minimum = 0)
    {
        if (entry == null) return value;
        if (Function(entry, [value]) is not [var mapped] || !double.IsFinite(mapped))
            throw new InvalidDataException("Invalid process ink function.");
        return Math.Clamp(mapped, minimum, 1);
    }

    // 10.3.2-3 / 10.4.2.2-3. Weight the original components. Clipping
    // individual RGB channels first loses part of K in saturated CMYK.
    double? NativeLightness(string name, double[]? values)
    {
        if (name is "DeviceGray" or "G" && values is [var gray]) return Math.Clamp(gray,0,1);
        if (name is "DeviceRGB" or "RGB" && values is [var r,var g,var b] && OutputProfile(3) == null)
            return .30*r+.59*g+.11*b;
        if (name is "DeviceCMYK" or "CMYK" && values is [var c,var m,var y,var k] && OutputProfile(4) == null)
            return 1-Math.Clamp(.30*c+.59*m+.11*y+k,0,1);
        return null;
    }

    // Preserve native colorants through separation. Conversion through RGB
    // would lose e.g. the difference between black and three coloured inks.
    uint PrintColor(State state, object? space, double[]? values, uint rgba, bool over,
        bool nonzero = false, Ink? inherited = null, int depth = 0,bool remap = true)
    {
        if (depth > 8) throw new InvalidDataException("Recursive plate colour space.");
        if ((rgba >> 24) == 0 || !Printing) return rgba;
        var output = Device!;
        int channel = Array.IndexOf(ProcessPlates, output.Colorant);
        string name = SpaceName(space);
        // ISO 32000 14.11.4. In a preseparated file the gray value
        // controls the selected physical ink, including an arbitrary spot.
        if (output.Preseparated && name is "DeviceGray" or "G" && values is [var tone])
            return Light(rgba,1-tone);
        if (values != null && name is "I" or "Indexed" && file.Array(space) is { Length: >= 4 } table &&
            PaletteSample(table, values.FirstOrDefault()) is { } sample)
            return PrintColor(state,table[1],sample,rgba,over,depth:depth+1,remap:remap);
        if (values != null && remap && DeviceChannels(name) is > 0 and var count &&
            DefaultSpace(count) is { } remapped)
            return PrintColor(state, remapped, values, rgba, over,
                nonzero && TargetCalibration(remapped,output.Profile),depth:depth+1,remap:false);
        if (values != null && name == "ICCBased")
        {
            var profile = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
            if (Profile(profile) == null)
            {
                var alternate = IccAlternate(profile,values.Length);
                return PrintColor(state,alternate,AlternateSamples(alternate,values),rgba,over,depth:depth+1,remap:remap);
            }
        }
        if (values != null && space != null && name is "Separation" or "DeviceN")
        {
            if (!output.Monochrome) return PrintNamed(state,space,values,rgba,over,depth,remap);
            // Keep the alternate's native samples until the device
            // conversion. RGB preview has already clipped C+K, M+K, Y+K.
            if (file.Array(space) is [_,var inkName,var other,var fn,..] special)
            {
                if (name=="Separation" && file.Name(inkName)=="None" ||
                    name=="DeviceN" && file.Array(inkName).All(v=>file.Name(v)=="None")) return 0;
                if (name=="Separation" && file.Name(inkName)=="All" && values.Length!=0)
                    return Light(rgba,values[0]);
                if (name=="DeviceN" && ProcessOf(special) is { } process && process.Positions.Length==values.Length)
                    return PrintColor(state,process.Space,ProcessSamples(process,values),rgba,over,depth:depth+1,remap:remap);
                return PrintColor(state,other,TintSamples(other,fn,values),rgba,over,depth:depth+1,remap:remap);
            }
        }
        if (output.Profile != null && (output.Process || output.Monochrome) && values != null &&
            (DeviceChannels(name) != 0 || name is "ICCBased" or "Lab" or "CalGray" or "CalRGB"))
        {
            if (over && nonzero && channel >= 0 && values is { Length:4 } && values[channel] == 0 &&
                (name is "DeviceCMYK" or "CMYK" && (output.NativeOutputIntent || OutputProfile(4) == null) ||
                 TargetCalibration(space,output.Profile))) return 0;
            return ProofInk(output.Profile,space,values,rgba,channel);
        }
        if (output.Monochrome)
        {
            double gray = NativeLightness(name,values) ??
                (.30*((rgba>>16)&255) + .59*((rgba>>8)&255) + .11*(rgba&255))/255d;
            return Light(rgba, 1-gray);
        }
        if (values == null && inherited != null)
        {
            int i = Array.IndexOf(inherited.Names, output.Colorant);
            if (i < 0) i = Array.IndexOf(inherited.Names, "All");
            if (i < 0) return over ? 0 : Light(rgba, 0);
            return Light(rgba, inherited.Tints[i]);
        }
        if (channel < 0) return over ? 0 : Light(rgba, 0);
        if (name is "DeviceCMYK" or "CMYK" && values is { Length: 4 })
        {
            double ink = values[channel];
            return over && nonzero && ink == 0 ? 0 : Light(rgba, ink);
        }
        if (name is "DeviceGray" or "G" && values is [var grayValue])
            return Light(rgba, channel == 3 ? 1-grayValue : 0);

        double r = (rgba >> 16 & 255) / 255d, g1 = (rgba >> 8 & 255)/255d, b = (rgba & 255)/255d;
        if (name is "DeviceRGB" or "RGB" && values is [var red, var green, var blue] && OutputProfile(3) == null)
            (r, g1, b) = (red, green, blue);
        double black = Math.Clamp(1 - Math.Max(r, Math.Max(g1,b)), 0, 1);
        bool classic = name is "DeviceRGB" or "RGB" && OutputProfile(3) == null;
        if (channel == 3) return Light(rgba, classic ? DeviceFunction(state.BlackGeneration,black) : black);
        double removal = classic ? DeviceFunction(state.UndercolorRemoval,black,-1) : black;
        return Light(rgba, 1 - (channel == 0 ? r : channel == 1 ? g1 : b) - removal);
    }

    int Region(State s, bool stroke, object? space, bool masked = false)
    {
        if (!Printing || Device!.ComponentReplay) return 0;
        if (!Device.ObjectBased && (masked || s.SuppressTransfer || s.Mask != null || s.Blend != "normal" ||
            (stroke ? s.StrokeAlpha : s.FillAlpha) != 1)) return 0;
        bool gray = SpaceName(space) is "DeviceGray" or "G" && DefaultSpace(1) == null;
        return Device!.Register(s.Halftone, s.NativeTransfer, s.ScreenOrigin, gray && !Device.Preseparated);
    }

    // A computed colour does not use OPM 1 for individual sample values.
    // Whether the channel is absent therefore depends on the colour space
    // alone. A stencil, conversely, uses the current elementary paint.
    bool UnmarkedChannel(State s, object? space, bool stencil = false, int depth = 0)
    {
        if (!Printing || !Device!.SelectingObjects || !s.FillOverprint || Device.Monochrome ||
            Device.Preseparated || space == null || depth > 8) return false;
        string kind = SpaceName(space);
        if (kind is "Indexed" or "I" && file.Array(space) is [_,var baseSpace,..])
            return UnmarkedChannel(s,baseSpace,false,depth+1);
        if (kind is "Separation" or "DeviceN")
        {
            var map = InkMap(space);
            if (map.Invisible) return false;
            if (!map.Native && file.Array(space) is [_,_,var alternate,..])
                return UnmarkedChannel(s,alternate,false,depth+1);
            return map.Slot < 0 && (!Device.Process || map.ProcessSlots.Length == 0 && map.Missing.Count == 0);
        }
        if (stencil && s.NonzeroOverprint && s.FillSource?.Values is {Length:4} ink && GroupCmyk(NativeCmyk,space))
        {
            int channel = Array.IndexOf(ProcessPlates, Device.Colorant);
            return ink.Any(c=>c>0) && (channel < 0 || ink[channel] == 0);
        }
        return !Device.Process;
    }

    void PrintPath(State s, VectorPath path)
    {
        bool missingFill = false, missingStroke = false;
        uint? Paint(uint? color, bool stroke)
        {
            if (color == null) return null;
            var input = stroke ? s.StrokeSource : s.FillSource;
            var saved = colorResources;
            try
            {
                if (input.HasValue) colorResources = input.Value.Resources;
                uint value = PrintColor(s, stroke ? s.StrokeSpace : s.FillSpace, input?.Values, color.Value | 0xff000000,
                    stroke ? s.StrokeOverprint : s.FillOverprint, s.NonzeroOverprint, stroke ? s.StrokeInk : s.FillInk);
                if (s.AlphaIsShape && (color.Value >> 24) == 0) return null;
                if ((value >> 24) == 0)
                {
                    if (Device!.SelectingObjects && (stroke ? s.StrokeOverprint : s.FillOverprint))
                    {
                        var space = stroke ? s.StrokeSpace : s.FillSpace;
                        // Neither None nor an all-zero nonzero-overprint
                        // paint marks another channel on this device.
                        bool marksOther = SpaceName(space) switch
                        {
                            "Separation" or "DeviceN" => space != null && !InkMap(space).Invisible,
                            "DeviceCMYK" or "CMYK" or "ICCBased" when s.NonzeroOverprint && GroupCmyk(NativeCmyk,space) =>
                                input?.Values is not {Length:4} ink || ink.Any(v=>v>0),
                            _ => true
                        };
                        if (stroke) missingStroke = marksOther;
                        else missingFill = marksOther;
                    }
                    return null;
                }
                return value & 0x00ffffff | color.Value & 0xff000000;
            }
            finally { colorResources = saved; }
        }
        uint? fill = Paint(path.Fill, false), stroke = Paint(path.Stroke?.Color, true);
        if (missingFill || missingStroke)
            Emit(s,Device!.Unmarked(path with
            {
                Fill = missingFill ? path.Fill : null, Stroke = missingStroke ? path.Stroke : null,
                DeviceRegion = (missingFill ? Region(s,false,s.FillSpace) : 0,
                    missingStroke ? Region(s,true,s.StrokeSpace) : 0)
            }));
        if (fill == null && stroke == null) return;
        var plane = path with
        {
            Fill = fill, Stroke = stroke is uint c ? path.Stroke! with { Color = c } : null,
            DeviceRegion = (fill == null ? 0 : Region(s, false, s.FillSpace),
                stroke == null ? 0 : Region(s, true, s.StrokeSpace))
        };
        if (fill != null && stroke == null && path.Stroke != null && !CombinedOverprint(s))
            Emit(s, CombinedKnockout(plane with { Stroke = path.Stroke },false,s.AlphaIsShape));
        else Emit(s,plane);
    }
}
