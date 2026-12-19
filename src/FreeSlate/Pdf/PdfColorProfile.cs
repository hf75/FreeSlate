using FreeSlate.Pdf;
using System.Buffers.Binary;

namespace FreeSlate;

/// <summary>A local ICC.1 profile. Instances own their bytes and cache compiled
/// transforms separately for each direction, rendering intent and BPC policy.
/// DeviceLink, named-colour and abstract profiles are not PDF source profiles.</summary>
public sealed class PdfColorProfile
{
    readonly byte[] data;
    internal ReadOnlySpan<byte> Encoding => data;
    readonly Dictionary<(string Intent, bool Bpc, bool Destination), IccProfile> cache = [];
    readonly System.Threading.Lock gate = new();

    /// <summary>ICC profile levels required for readers of each edition.</summary>
    public static string RequiredVersion(string pdfEdition) => pdfEdition switch
    {
        "1.7" => "4.2",
        "2.0" => "4.3",
        _ => throw new ArgumentException("Expected 1.7 or 2.0.", nameof(pdfEdition))
    };

    public string ColorSpace { get; }
    public int Components { get; }
    public string Version { get; }
    public string DeviceClass { get; }

    public PdfColorProfile(ReadOnlySpan<byte> profile)
    {
        if (profile.Length is < 132 or > 64*1024*1024 ||
            profile[8] is not (2 or 4) || !profile.Slice(36,4).SequenceEqual("acsp"u8))
            throw new InvalidDataException("Expected a bounded ICC v2 or v4 profile.");
        long length = BinaryPrimitives.ReadUInt32BigEndian(profile);
        if (length < 132 || length > profile.Length)
            throw new InvalidDataException("Invalid ICC profile size.");
        data = profile[..(int)length].ToArray();
        Version = $"{data[8]}.{data[9] >> 4}.{data[9] & 15}";
        DeviceClass = System.Text.Encoding.ASCII.GetString(data,12,4);
        if (DeviceClass is not ("scnr" or "mntr" or "prtr" or "spac"))
            throw new InvalidDataException("Unsupported ICC profile class.");
        ColorSpace = System.Text.Encoding.ASCII.GetString(data,16,4).TrimEnd();
        Components = ColorSpace switch
        {
            "GRAY" => 1,
            "RGB" or "Lab" => 3,
            "CMYK" => 4,
            _ => throw new InvalidDataException("Unsupported ICC device space.")
        };
    }

    internal IccProfile Get(string intent, bool compensate, bool destination)
    {
        if (intent is not ("RelativeColorimetric" or "AbsoluteColorimetric" or "Perceptual" or "Saturation"))
            throw new ArgumentException("Unknown ICC rendering intent.", nameof(intent));
        if (intent == "AbsoluteColorimetric") compensate = false;
        lock (gate)
        {
            var key = (intent,compensate,destination);
            if (cache.TryGetValue(key, out var item)) return item;
            return cache[key] = IccProfile.Parse(data, Components, intent, compensate, destination)
                ?? throw new InvalidDataException(destination ? "No usable ICC destination transform." :
                    "No usable ICC source transform.");
        }
    }

    /// <summary>Convert packed samples through D50 profile connection space.
    /// Use native Lab units and normalized values from 0 to 1 for the other
    /// spaces. Components remain floating point throughout the conversion.</summary>
    public double[] ConvertTo(PdfColorProfile target, ReadOnlySpan<double> samples,
        string intent = "RelativeColorimetric", bool compensate = false, CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(target);
        token.ThrowIfCancellationRequested();
        if (samples.Length % Components != 0 || samples.Length / Components > 4_000_000)
            throw new ArgumentException("Expected full ICC samples within the four million pixel limit.", nameof(samples));
        var input = Get(intent, compensate, false);
        var output = target.Get(intent, compensate, true);
        int n = samples.Length/Components;
        var result = new double[n*target.Components];
        var color = new double[Components];
        for (int i = 0; i < n; i++)
        {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            for (int c = 0; c < Components; c++)
            {
                double value = samples[i*Components+c];
                if (!double.IsFinite(value)) throw new ArgumentException("Non-finite ICC component.", nameof(samples));
                color[c] = ColorSpace == "Lab" ? Math.Clamp(value, c == 0 ? 0 : -128, c == 0 ? 100 : 127) :
                    Math.Clamp(value,0,1);
            }
            output.FromPcs(input.Pcs(color), result.AsSpan(i*target.Components, target.Components));
        }
        return result;
    }
}
