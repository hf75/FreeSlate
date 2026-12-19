namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    internal bool UseInkMixingHints { get; init; }

    sealed record MixingInk(int Slot, string Name, object? Space, int Component, Dict? Gain, double Solidity, int[]? Process = null);
    readonly Dictionary<object?[], MixingInk[]?> mixingPlans = [];

    // ISO 32000-2 8.6.6.5, Table 72. Choose the same substrate model for
    // all DeviceN instances. A missing individual ink definition makes the
    // alternate transform the only available description of that mixture.
    MixingInk[]? MixingPlan(object?[] spec)
    {
        if (mixingPlans.TryGetValue(spec, out var saved)) return saved;
        if (mixingPlans.Count >= 65_536) throw new InvalidDataException("DeviceN mixing plan limit.");
        mixingPlans.Add(spec, null);
        string[] names = file.Array(spec[1]).Select(k => file.Name(k)).ToArray();
        if (names.Length is 0 or > PdfFile.MaxColorComponents) return null;
        Dictionary<string, int> indices = new(StringComparer.Ordinal);
        for (int i = 0; i < names.Length; i++)
            if (names[i] != "None" && !indices.TryAdd(names[i],i)) return null;
        var attributes = file.Dictionary(spec.ElementAtOrDefault(4));
        var spot = file.Dictionary(attributes?.Get("Colorants"));
        var process = file.Dictionary(attributes?.Get("Process"));
        object? model = file.Resolve(process?.Get("ColorSpace"));
        var components = file.Array(process?.Get("Components")).Select(k => file.Name(k)).ToArray();
        var hints = file.Dictionary(attributes?.Get("MixingHints"));
        var solidities = file.Dictionary(hints?.Get("Solidities"));
        var curves = file.Dictionary(hints?.Get("DotGain"));
        var order = file.Array(hints?.Get("PrintingOrder"));
        if (components.Length > 4) return null;
        if (order.Length > PdfFile.MaxColorComponents) throw new InvalidDataException("DeviceN printing order limit.");
        var sequence = order.Length == 0 ? names : order.Select(k => file.Name(k)).ToArray();
        List<MixingInk> result = [];
        HashSet<string> seen = [];
        bool processAdded = false;
        foreach (var name in sequence)
        {
            if (!indices.TryGetValue(name, out int index)) continue;
            if (!seen.Add(name)) return null;
            int channel = Array.IndexOf(components, name);
            bool described = channel >= 0;
            if (!described) channel = Array.IndexOf(ProcessPlates, name);
            object? separation = spot?.Get(name);
            if (described && Components(model) != 4)
            {
                if (processAdded) continue;
                if (components.Length is not (1 or 3) || Components(model) != components.Length) return null;
                int[] slots = components.Select(k => Array.IndexOf(names,k)).ToArray();
                if (slots.Any(k => k < 0)) return null;
                result.Add(new(index, name, model, -2, null, 0, slots));
                processAdded = true;
                continue;
            }
            if (channel < 0 && (SpaceName(separation) != "Separation" ||
                file.Array(separation) is not [_, var key, _, _] || file.Name(key) != name)) return null;
            bool profiled = described && SpaceName(model) == "ICCBased" ||
                channel >= 0 && OutputProfile(4) != null;
            Dict? curve = profiled ? null : file.Dictionary(curves?.Get(name) ?? curves?.Get("Default"));
            double solidity = profiled ? 0 : Math.Clamp(file.Num(solidities?.Get(name) ?? solidities?.Get("Default")), 0, 1);
            result.Add(new(index, name, described ? model : channel >= 0 ? "DeviceCMYK" : separation, channel, curve, solidity));
        }
        if (names.Any(n => n != "None" && !seen.Contains(n))) return null;
        return mixingPlans[spec] = result.ToArray();
    }

    uint MixInks(MixingInk[] inks, double[] tints, int depth)
    {
        // Area coverage on white paper. Fraction (1-t) leaves paper or
        // earlier inks unchanged. The covered fraction filters them for
        // transparent inks and replaces them for opaque inks.
        double red = 1, green = 1, blue = 1;
        if (inks.Length == 0) return 0;
        foreach (var ink in inks)
        {
            if (ink.Slot >= tints.Length) throw new InvalidDataException("Missing DeviceN component.");
            if (ink.Process is { } indices)
            {
                if (indices.Any(k => k >= tints.Length)) throw new InvalidDataException("Missing process component.");
                uint process = Color(ink.Space, indices.Select(k => tints[k]).ToArray(), depth+1);
                red *= ((process>>16)&255)/255d;
                green *= ((process>>8)&255)/255d;
                blue *= (process&255)/255d;
                continue;
            }
            double area = DeviceFunction(ink.Gain, Math.Clamp(tints[ink.Slot], 0, 1));
            if (area <= 0) continue;
            if (ink.Component < 0 && ink.Gain == null && ink.Solidity == 0)
            {
                uint preview = Color(ink.Space, [area], depth+1);
                red *= ((preview>>16)&255)/255d;
                green *= ((preview>>8)&255)/255d;
                blue *= (preview&255)/255d;
                continue;
            }
            double[] values = ink.Component < 0 ? [1] : new double[4];
            if (ink.Component >= 0) values[ink.Component] = 1;
            uint solid = Color(ink.Space, values, depth+1);
            double Mix(double paper, double layer) =>
                (1-area)*paper + area*layer*((1-ink.Solidity)*paper + ink.Solidity);
            red = Mix(red, ((solid >> 16) & 255)/255d);
            green = Mix(green, ((solid >> 8) & 255)/255d);
            blue = Mix(blue, (solid & 255)/255d);
        }
        return Rgb(red, green, blue);
    }
}
