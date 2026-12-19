using System.Buffers.Binary;

namespace FreeSlate.Pdf;

// ICC.1:2022 §§6.3, 8–10. Source transforms and optional device destinations.
// Keep sampled curves and colour tables as bounded slices of the decoded profile.
internal sealed partial class IccProfile
{
    const double WhiteX = 0.9642, WhiteZ = 0.8249;
    readonly int channels;
    readonly bool labPcs, labSource;
    readonly double scaleX = 1, scaleY = 1, scaleZ = 1;
    readonly double blackScale = 1;
    public bool EstimatedBlackPoint { get; }
    readonly Curve[] input;
    readonly double[]? colorants;
    readonly Pipeline? lut;
    readonly MultiProcess? floating;

    static int U16(ReadOnlySpan<byte> b, int i) => BinaryPrimitives.ReadUInt16BigEndian(b[i..]);
    static int U32(ReadOnlySpan<byte> b, int i) => checked((int)BinaryPrimitives.ReadUInt32BigEndian(b[i..]));
    static double Fixed(ReadOnlySpan<byte> b, int i) => BinaryPrimitives.ReadInt32BigEndian(b[i..]) / 65536.0;
    static double Unit(double x) => x > 0 ? Math.Min(1, x) : 0;

    static double[] Numbers(ReadOnlySpan<byte> bytes, int start, int count)
    {
        var result = new double[count];
        for (int i = 0; i < count; i++) result[i] = Fixed(bytes, start + i * 4);
        return result;
    }

    public static IccProfile? Parse(byte[] profile, int components) => Parse(profile, components, "RelativeColorimetric");

    public static IccProfile? Parse(byte[] profile, int components, string intent, bool compensate = false, bool destination = false)
    {
        if (components is not (1 or 3 or 4) || profile.Length < 132 || !profile.AsSpan(36, 4).SequenceEqual("acsp"u8))
            return null;
        try
        {
            return new IccProfile(profile.AsMemory(0, U32(profile, 0)), components, intent, compensate, destination);
        }
        // Truncated slices and counts that overflow a buffer offset make the transform unusable.
        catch (Exception ex) when (ex is ArgumentOutOfRangeException or OverflowException or InvalidDataException)
        {
            return null;
        }
    }

    IccProfile(ReadOnlyMemory<byte> data, int components, string intent, bool compensate, bool destination)
    {
        var header = data.Span[..128];
        if (header[8] is not (2 or 4) || header[12..16].SequenceEqual("link"u8)) throw new InvalidDataException();
        var source = header[16..20];
        labSource = source.SequenceEqual("Lab "u8);
        channels = components;
        bool gray = source.SequenceEqual("GRAY"u8), rgb = source.SequenceEqual("RGB "u8);
        if (channels != (gray ? 1 : rgb || labSource ? 3 : source.SequenceEqual("CMYK"u8) ? 4 : 0))
            throw new InvalidDataException();
        labPcs = header[20..24].SequenceEqual("Lab "u8);
        if (!labPcs && !header[20..24].SequenceEqual("XYZ "u8)) throw new InvalidDataException();

        int count = U32(data.Span, 128);
        if (count > 4096 || count > (data.Length - 132) / 12) throw new InvalidDataException();
        ReadOnlyMemory<byte> Tag(ReadOnlySpan<byte> name)
        {
            for (int i = 0; i < count; i++)
            {
                var entry = data.Span.Slice(132 + i * 12, 12);
                if (!entry[..4].SequenceEqual(name)) continue;
                int offset = U32(entry, 4), length = U32(entry, 8);
                if (offset < 132 + count * 12 || length < 8) throw new InvalidDataException();
                return data.Slice(offset, length);
            }
            return default;
        }

        static double[] Xyz(ReadOnlyMemory<byte> tag)
        {
            if (!tag.Span.StartsWith("XYZ "u8)) throw new InvalidDataException();
            return Numbers(tag.Span, 8, 3);
        }

        // ICC.1, 8.10. A supported multi-process tag for this exact intent
        // takes precedence. There is no generic fallback to D2B0.
        MultiProcess? Floating(ReadOnlySpan<byte> tag, int from, int to)
        {
            if (data.Span[8] != 4) return null;
            try
            {
                var values = Tag(tag);
                return values.IsEmpty ? null : new MultiProcess(values, from, to);
            }
            catch (Exception ex) when (ex is ArgumentOutOfRangeException or OverflowException or InvalidDataException or NotSupportedException)
            {
                return null;
            }
        }
        floating = header[12..16].SequenceEqual("abst"u8) ? Floating("D2B0"u8, channels, 3) : intent switch
        {
            "AbsoluteColorimetric" => Floating("D2B3"u8, channels, 3),
            "RelativeColorimetric" => Floating("D2B1"u8, channels, 3),
            "Saturation" => Floating("D2B2"u8, channels, 3),
            _ => Floating("D2B0"u8, channels, 3)
        };

        // A v2 monitor can record its native display white even though its
        // colourants already include full chromatic adaptation to D50.
        bool legacyDisplay = header[8] == 2 && header[12..16].SequenceEqual("mntr"u8);
        if (intent == "AbsoluteColorimetric" && floating == null && !legacyDisplay && Tag("wtpt"u8) is { IsEmpty: false } white)
        {
            var xyz = Xyz(white);
            scaleX = xyz[0] / WhiteX;
            scaleY = xyz[1];
            scaleZ = xyz[2] / WhiteZ;
        }

        ReadOnlyMemory<byte> transform = floating != null ? default : intent switch
        {
            "Saturation" => Tag("A2B2"u8),
            "RelativeColorimetric" or "AbsoluteColorimetric" => Tag("A2B1"u8),
            _ => default
        };
        if (transform.IsEmpty && floating == null) transform = Tag("A2B0"u8);
        if (floating != null) input = [];
        else if (!transform.IsEmpty)
        {
            lut = new Pipeline(transform, channels);
            input = lut.Input;
        }
        else if (destination && (!gray && !rgb || Tag(gray ? "kTRC"u8 : "rTRC"u8).IsEmpty))
            input = [];
        else if (gray) input = [Curve.Read(Tag("kTRC"u8), out _)];
        else if (rgb && !labPcs)
        {
            input = [Curve.Read(Tag("rTRC"u8), out _), Curve.Read(Tag("gTRC"u8), out _), Curve.Read(Tag("bTRC"u8), out _)];
            var r = Xyz(Tag("rXYZ"u8));
            var g = Xyz(Tag("gXYZ"u8));
            var b = Xyz(Tag("bXYZ"u8));
            colorants = [r[0], g[0], b[0], r[1], g[1], b[1], r[2], g[2], b[2]];
        }
        else throw new InvalidDataException();

        if (destination)
        {
            // BToD is an exact-intent path. Without it, use the requested
            // BToA transform or the perceptual default of this destination.
            inverseFloat = intent switch
            {
                "AbsoluteColorimetric" => Floating("B2D3"u8, 3, channels),
                "RelativeColorimetric" => Floating("B2D1"u8, 3, channels),
                "Saturation" => Floating("B2D2"u8, 3, channels),
                _ => Floating("B2D0"u8, 3, channels)
            };
            if (inverseFloat == null)
            {
                var toDevice = intent switch
                {
                    "Saturation" => Tag("B2A2"u8),
                    "RelativeColorimetric" or "AbsoluteColorimetric" => Tag("B2A1"u8),
                    _ => default
                };
                if (toDevice.IsEmpty) toDevice = Tag("B2A0"u8);
                if (!toDevice.IsEmpty) inverseLut = new Pipeline(toDevice, channels, reverse: true);
                else
                {
                    if (colorants != null) inverseMatrix = Invert(colorants);
                    else if (!gray || input.Length != 1 || floating != null || lut != null)
                        throw new InvalidDataException("Profile lacks a destination transform.");
                    inverseCurves = input.Select(MakeInverse).ToArray();
                }
            }
            if (intent == "AbsoluteColorimetric" && inverseFloat == null && !legacyDisplay &&
                Tag("wtpt"u8) is { IsEmpty: false } targetWhite)
            {
                var xyz = Xyz(targetWhite);
                if (xyz.Any(v => v <= 0)) throw new InvalidDataException("Invalid destination white.");
                whiteInverse = (WhiteX / xyz[0], 1 / xyz[1], WhiteZ / xyz[2]);
            }
        }

        if (compensate && intent != "AbsoluteColorimetric" && (input.Length != 0 || floating != null))
        {
            double y;
            // For a floating-point PCS, both XYZ and Lab encode a perfect
            // absorber as the triple (0,0,0), including the chromatic axes.
            double[]? ink = channels == 4 ? new double[MultiProcess.MaxChannels] : null;
            if (ink != null && Floating("B2D0"u8, 3, channels) is { } inverse && inverse.Transform(ink))
                y = ToPcs(ink, null).Y;
            else if (channels == 4 && !Tag("B2A0"u8).IsEmpty)
            {
                try
                {
                    // Output-capable CMYK: the source's perceptual PCS-to-device
                    // transform defines a printable local black, respecting ink limits.
                    var reverse = new Pipeline(Tag("B2A0"u8), channels, reverse: true);
                    var local = new double[4];
                    if (labPcs) local[1] = local[2] = reverse.LegacyLab ? 32768.0/65535 : 128.0/255;
                    for (int i = 0; i < 3; i++) local[i] = reverse.Input[i].Apply(local[i]);
                    reverse.Transform(local,labPcs);
                    y = ToPcs(local, null).Y;
                }
                catch (Exception ex) when (ex is ArgumentOutOfRangeException or OverflowException or InvalidDataException)
                {
                    // Keep the usable forward transform even with a damaged inverse.
                    EstimatedBlackPoint = true;
                    y = Darkest();
                }
            }
            else y = Darkest();

            if (destination && (inverseFloat != null || inverseLut != null))
                y = DestinationBlack(data,intent,y);
            // ISO 18619, 4.2.3 and 4.2.6. Neutralize the source black and
            // constrain its L* to 50. The matrix sRGB destination has Yblack=0.
            blackScale = 1 / (1 - Math.Clamp(y, 0, InvLab(66.0/116)));
        }
    }

    double Darkest()
    {
        double Y(params double[] values) => ToPcs(values, null).Y;
        if (labSource) return Y(0, 0, 0);
        if (channels == 1) return Math.Min(Y(0), Y(1));
        if (channels == 3) return Math.Min(Y(0, 0, 0), Y(1, 1, 1));
        return Math.Min(Math.Min(Y(0, 0, 0, 0), Y(1, 1, 1, 1)),
            Math.Min(Y(0, 0, 0, 1), Y(1, 1, 1, 0)));
    }

    public uint ToRgb(double[] values) => ToRgb(values, null);

    public uint ToRgb(double[] values, double[]? ranges)
    {
        if (values.Length < channels) return 0xff000000;
        var (x,y,z) = Pcs(values, ranges);
        return PcsRgb(x,y,z);
    }

    internal static uint PcsRgb(double x, double y, double z)
    {
        // Inverse sRGB colourant matrix, Bradford adapted from D65 to ICC D50.
        return 0xff000000 | Encode(3.134186364*x - 1.617208959*y - 0.490694064*z) << 16
                          | Encode(-0.978748504*x + 1.916130097*y + 0.033433399*z) << 8
                          | Encode(0.071963928*x - 0.228993873*y + 1.405753733*z);
    }

    (double X, double Y, double Z) ToPcs(double[] values, double[]? ranges)
    {
        double Value(int i)
        {
            double v = values[i];
            if (ranges == null || ranges.Length != 2 * channels) return labSource ? v : Unit(v);
            double low = ranges[2*i], high = ranges[2*i+1];
            return low <= high ? Math.Clamp(v, low, high) : v;
        }
        double x, y, z;
        if (floating != null)
        {
            Span<double> v = stackalloc double[MultiProcess.MaxChannels];
            for (int i = 0; i < channels; i++) v[i] = Value(i);
            if (!floating.Transform(v)) return (0, 0, 0);
            // ICC.1, 6.3.4. Floating-point PCS values are actual XYZ or
            // L*,a*,b* values, without legacy integer scaling or bias.
            if (!labPcs) return (v[0], v[1], v[2]);
            double f = (v[0] + 16) / 116;
            return (WhiteX * InvLab(f + v[1] / 500), InvLab(f), WhiteZ * InvLab(f - v[2] / 200));
        }
        if (lut != null)
        {
            Span<double> v = stackalloc double[4];
            for (int i = 0; i < channels; i++)
            {
                double value = Value(i);
                if (labSource)
                {
                    value = i == 0 ? value / 100 : (value + 128) / 255;
                    if (lut.LegacyLab) value *= 65280.0 / 65535;
                }
                v[i] = input[i].Apply(value);
            }
            lut.Transform(v);
            if (labPcs)
            {
                // lut16Type uses the legacy 0xff00 endpoint for L*=100 and a*=b*=127.
                double scale = lut.LegacyLab ? 65535.0 / 65280 : 1;
                double f = (100 * Unit(scale * v[0]) + 16) / 116;
                x = WhiteX * InvLab(f + (255 * scale * v[1] - 128) / 500);
                y = InvLab(f);
                z = WhiteZ * InvLab(f - (255 * scale * v[2] - 128) / 200);
            }
            else
            {
                const double xyzScale = 65535.0 / 32768;
                x = v[0] * xyzScale;
                y = v[1] * xyzScale;
                z = v[2] * xyzScale;
            }
        }
        else if (colorants != null)
        {
            double r = input[0].Apply(Value(0)), g = input[1].Apply(Value(1)), b = input[2].Apply(Value(2));
            x = colorants[0]*r + colorants[1]*g + colorants[2]*b;
            y = colorants[3]*r + colorants[4]*g + colorants[5]*b;
            z = colorants[6]*r + colorants[7]*g + colorants[8]*b;
        }
        else
        {
            y = input[0].Apply(Value(0));
            if (labPcs) y = InvLab((100*y + 16) / 116);
            x = WhiteX * y;
            z = WhiteZ * y;
        }

        return (x, y, z);
    }

    static double InvLab(double t) => t > 6.0/29 ? t*t*t : (t - 4.0/29) * 108/841;

    // Quantise once in linear light instead of raising three doubles to a power per pixel.
    static readonly byte[] Srgb = MakeSrgb();
    static byte[] MakeSrgb()
    {
        var table = new byte[65536];
        for (int i = 0; i < table.Length; i++)
        {
            double v = i / 65535.0;
            table[i] = (byte)Math.Round(255 * (v <= 0.0031308 ? 12.92*v : 1.055*Math.Pow(v, 1/2.4) - 0.055));
        }
        return table;
    }

    static uint Encode(double x) => Srgb[(int)(Unit(x) * 65535 + 0.5)];

    sealed class Curve
    {
        readonly ReadOnlyMemory<byte> samples;
        readonly int bytes;
        readonly double[]? parameters, levels;
        public static readonly Curve Identity = new();

        Curve() { }
        public Curve(ReadOnlyMemory<byte> samples, int bytes)
        {
            this.samples = samples;
            this.bytes = bytes;
        }

        Curve(double[] values)
        {
            parameters = values;
            if (values[0] <= 0 || (values.Length is 3 or 4 && values[1] == 0)) throw new InvalidDataException();
            levels = new double[256];
            for (int i = 0; i < levels.Length; i++) levels[i] = Formula(i / 255.0);
        }

        public static Curve Read(ReadOnlyMemory<byte> tag, out int used)
        {
            var b = tag.Span;
            if (b.StartsWith("curv"u8))
            {
                int count = U32(b, 8);
                used = checked(12 + 2 * count);
                if (count == 0) return Identity;
                if (count == 1) return new Curve([U16(b, 12) / 256.0]);
                return new Curve(tag.Slice(12, used - 12), 2);
            }
            if (!b.StartsWith("para"u8)) throw new InvalidDataException();
            int n = U16(b, 8) switch { 0 => 1, 1 => 3, 2 => 4, 3 => 5, 4 => 7, _ => throw new InvalidDataException() };
            used = 12 + 4 * n;
            return new Curve(Numbers(b, 12, n));
        }

        double Formula(double x)
        {
            var p = parameters!;
            if (p.Length == 1) return Math.Pow(x, p[0]);
            double basis = Math.Max(0, p[1]*x + p[2]);
            return Unit(p.Length switch
            {
                3 => x >= -p[2]/p[1] ? Math.Pow(basis, p[0]) : 0,
                4 => (x >= -p[2]/p[1] ? Math.Pow(basis, p[0]) : 0) + p[3],
                5 => x >= p[4] ? Math.Pow(basis, p[0]) : p[3]*x,
                _ => x >= p[4] ? Math.Pow(basis, p[0]) + p[5] : p[3]*x + p[6]
            });
        }

        public double Apply(double x)
        {
            x = Unit(x);
            if (levels != null)
            {
                double index = x * 255;
                return index == (int)index ? levels[(int)index] : Formula(x);
            }
            if (samples.IsEmpty) return x;
            int last = samples.Length / bytes - 1;
            double pos = x * last;
            int i = Math.Min((int)pos, last - 1);
            var b = samples.Span;
            int a = bytes == 1 ? b[i] : U16(b, 2*i);
            int next = bytes == 1 ? b[i+1] : U16(b, 2*i + 2);
            return (a + (next - a) * (pos - i)) / (bytes == 1 ? 255.0 : 65535.0);
        }
    }
}
