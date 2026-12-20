namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // ISO 32000 §8.6.5.6. Defaults belong to the current resource dictionary.
    // Forms, patterns and Type 3 glyphs can therefore remap the same image differently.
    Dict? colorResources;
    internal int? SelectedOutputIntent { get; init; }
    readonly Dictionary<(Dict Resources, int Count), object?> defaults = [];
    readonly Dictionary<(int Count, string Intent, bool Compensate), IccProfile?> outputProfiles = [];

    static int DeviceChannels(string name) => name switch
    {
        "DeviceGray" or "G" => 1,
        "DeviceRGB" or "RGB" => 3,
        "DeviceCMYK" or "CMYK" => 4,
        _ => 0
    };

    bool ValidDefault(object space, int count) =>
        Components(space) == count && SpaceName(space) is "DeviceGray" or "DeviceRGB" or "DeviceCMYK" or
            "CalGray" or "CalRGB" or "ICCBased" or "DeviceN" or "Separation";

    object? DefaultSpace(int count)
    {
        if (count == 0 || colorResources == null) return null;
        var key = (colorResources, count);
        if (defaults.TryGetValue(key, out var cached)) return cached;
        string name = count switch { 1 => "DefaultGray", 3 => "DefaultRGB", _ => "DefaultCMYK" };
        var replacement = file.Resolve(colorResources.Get(name));
        if (replacement != null)
        {
            if (file.Validating) CheckColorSpace(replacement);
            string type = SpaceName(replacement);
            if (!ValidDefault(replacement, count))
            {
                file.Warnings.Add($"Invalid /{name} colour space");
                if (file.Validating) file.Violation("8.6.5.6", "color.default", $"/{name} has an invalid replacement colour space.");
                replacement = null;
            }
            else if (DeviceChannels(type) == count) replacement = null;
        }
        return defaults[key] = replacement;
    }

    // Treat matching device samples as already expressed for the declared output
    // condition. A page's embedded profile takes precedence over the catalog's.
    IccProfile? OutputProfile(int count)
    {
        if (count == 0) return null;
        var key = (count, intent, CompensateIcc);
        if (outputProfiles.TryGetValue(key, out var cached)) return cached;

        IccProfile? FindProfile(Dict owner)
        {
            var entries = file.Array(owner.Get("OutputIntents"));
            if (SelectedOutputIntent is int chosen && (uint)chosen >= entries.Length)
                throw new ArgumentOutOfRangeException(nameof(SelectedOutputIntent));
            int first = SelectedOutputIntent ?? 0;
            int last = SelectedOutputIntent == null ? Math.Min(entries.Length, 4096) : first+1;
            for (int i = first; i < last; i++)
            {
                if (file.Dictionary(entries[i]) is not { } item) continue;
                try
                {
                    if (file.Dictionary(item.Get("DestOutputProfile")) is { } profile &&
                        profile.Get("N") != null && file.Num(profile.Get("N")) != count) continue;
                    if (file.IntentProfile(item) is not { } bytes) continue;
                    if (bytes.Length < 20) throw new InvalidDataException();
                    var device = bytes.AsSpan(16, 4);
                    if (!(count switch
                    {
                        1 => device.SequenceEqual("GRAY"u8),
                        3 => device.SequenceEqual("RGB "u8),
                        _ => device.SequenceEqual("CMYK"u8)
                    })) continue;
                    if (IccProfile.Parse(bytes, count, intent, CompensateIcc) is { } result)
                    {
                        if (result.EstimatedBlackPoint) file.Warnings.Add("Approximated CMYK black point without perceptual reverse transform");
                        return result;
                    }
                }
                catch (Exception ex) when (ex is NotSupportedException or InvalidDataException or OverflowException) { }
                file.Warnings.Add("Unsupported ICC output profile");
            }
            return null;
        }

        // The entire page list takes precedence, including a print condition
        // without a local profile. Do not mix it with the catalog's condition.
        return outputProfiles[key] = FindProfile(file.Resolve(page.Page.Get("OutputIntents")) == null ? file.Catalog : page.Page);
    }

    // 8.4.2 and 8.6. Store the source values in the legal component range.
    // Deferring clipping until after conversion can change the tint function,
    // a later rendering-intent change, or the ink used for overprinting.
    static bool UnitSamples(string family) => family is "DeviceGray" or "DeviceRGB" or "DeviceCMYK"
        or "CalGray" or "CalRGB" or "Separation" or "DeviceN";

    void ClipSamples(object? space, double[] samples)
    {
        if (samples.Length == 0) return;
        string family = SpaceName(space);
        if (family == "Pattern")
        {
            space = file.Array(space).ElementAtOrDefault(1);
            family = SpaceName(space);
        }
        if (UnitSamples(family))
        {
            for (int i = 0; i < samples.Length; i++) samples[i] = Math.Clamp(samples[i],0,1);
        }
        else if (family is "Indexed" or "I")
        {
            double high = Math.Clamp(file.Num(file.Array(space).ElementAtOrDefault(2)),0,255);
            samples[0] = Math.Clamp(Math.Floor(samples[0]+0.5),0,high);
        }
        else if (family is "ICCBased" or "Lab" && samples.Length <= 4 && samples.Length == Components(space))
        {
            var bounds = file.ImageRanges(space,samples.Length);
            for (int i = 0; i < samples.Length; i++)
                if (bounds[2*i] <= bounds[2*i+1])
                    samples[i] = Math.Clamp(samples[i],bounds[2*i],bounds[2*i+1]);
        }
    }

    // Selecting a space with CS/cs also resets its current colour (8.6.8).
    double[] InitialSamples(object? space)
    {
        string name = SpaceName(space);
        // A stencil pattern inherits its components from the underlying
        // space. SetColor may proof them before the first SCN/scn. Unwrap
        // just once because a Pattern cannot itself be a valid base.
        if (name == "Pattern" && file.Array(space).ElementAtOrDefault(1) is { } underlying)
        {
            space = underlying;
            name = SpaceName(space);
        }
        int count = Components(space);
        if (count < 1) throw new InvalidDataException("Color space component count.");
        if (count > PdfFile.MaxColorComponents) throw new NotSupportedException("Color space component count limit.");
        if (name is "CMYK" or "DeviceCMYK") return [0, 0, 0, 1];
        var values = new double[count];
        if (name is "Separation" or "DeviceN") Array.Fill(values, 1);
        if (name == "ICCBased")
        {
            var profile = file.Dictionary(file.Array(space).ElementAtOrDefault(1));
            var range = file.Numbers(profile?.Get("Range"));
            if (range.Length == 2*count)
                for (int i = 0; i < count; i++)
                    if (range[2*i] <= range[2*i+1]) values[i] = Math.Clamp(0, range[2*i], range[2*i+1]);
        }
        return values;
    }
}
