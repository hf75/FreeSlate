namespace FreeSlate.Pdf;

internal static partial class Jpx
{
    // ISO 32000-1 7.4.9, ITU-T T.801 Annex M. A 'colr' box is one
    // representation among alternatives. Preserve file order on ties.
    readonly record struct ColorSpec(int Method, int Priority, int Approximation, Reader Data);

    static void AddColor(List<ColorSpec> list, Reader r)
    {
        if (list.Count >= 128) throw Unsupported("colour specification count limit");
        int method = r.Byte(), priority = (sbyte)r.Byte(), approximation = r.Byte();
        list.Add(new(method, priority, approximation, r));
    }

    static bool UsableColor(ColorSpec spec, bool modern)
    {
        var data = spec.Data.Copy();
        if (spec.Method is 2 or 3)
            return data.Left >= 132 && data.Long() == data.Left + 4 && data.Skip(32).Long() == 0x61637370;
        if (spec.Method != 1 || data.Left < 4) return false;
        uint id = data.Long();
        return id switch
        {
            12 or 16 or 17 or 18 or 20 or 21 or 24 => data.Left == 0,
            14 => data.Left is 0 or 28,
            19 => !modern && data.Left is 0 or 24,
            _ => false
        };
    }

    static void ApplyColor(List<ColorSpec> colors, byte[] pixels, int[] depths, int size,
        ref bool alpha, out byte[]? icc, bool modern, bool inferAlpha)
    {
        icc = null;
        int channels = depths.Length;
        int available = channels - (alpha ? 1 : 0);
        int profileBudget = 32 * 1024 * 1024;
        foreach (var spec in colors.OrderByDescending(c => c.Priority).ThenBy(c => c.Approximation))
        {
            var data = spec.Data.Copy();
            if (spec.Method is 2 or 3)
            {
                if (data.Left is < 132 or > 16_777_216 || data.Left > profileBudget) continue;
                profileBudget -= data.Left;
                var profile = data.Bytes.AsSpan(data.Pos, data.Left).ToArray();
                if (IccProfile.Parse(profile, available) == null)
                {
                    if (!inferAlpha || alpha || IccProfile.Parse(profile, available - 1) == null) continue;
                    alpha = true;
                }
                icc = profile;
                return;
            }
            if (!UsableColor(spec, modern)) continue;
            uint color = data.Long();
            int components = color switch { 12 => 4, 17 => 1, _ => 3 };
            if (components != available && (!inferAlpha || alpha || components + 1 != available)) continue;
            if (color is 14 or 19)
            {
                if (!Perceptual(color, data, pixels, depths, size)) continue;
            }
            else if (color is 18 or 20 or 21 or 24) ConvertRgb(color, pixels, depths, size);
            alpha = channels > components;
            return;
        }
        // No supported representation. The caller chooses a device space
        // using the number of ordinary colour channels.
    }

    static void StoreRgb(byte[] pixels, int i, int size, uint rgb)
    {
        int step = size == 1 ? 1 : 257;
        WriteValue(pixels, i, size, (byte)(rgb >> 16) * step);
        WriteValue(pixels, i+1, size, (byte)(rgb >> 8) * step);
        WriteValue(pixels, i+2, size, (byte)rgb * step);
    }

    static void ConvertRgb(uint color, byte[] pixels, int[] depths, int size)
    {
        int maximum = size == 1 ? 255 : 65535;
        double[] unit = new double[3], half = new double[3];
        for (int c = 0; c < 3; c++)
        {
            double range = 1L << depths[c];
            unit[c] = (range - 1) / maximum;
            half[c] = range/2;
        }
        var xyz = color == 21 ? Interpreter.JpxXyz([0.9642, 1, 0.8249]) : null;
        static double Linear(double v) => v < 1.0/32 ? v/16 : Math.Pow(v, 1.8);
        int Clip(double v) => (int)Math.Clamp(v * maximum + 0.5, 0, maximum);
        for (int i = 0; i < pixels.Length/size; i += depths.Length)
        {
            double a = ReadValue(pixels, i, size), b = ReadValue(pixels, i+1, size), c = ReadValue(pixels, i+2, size);
            if (xyz != null)
            {
                // PIMA 7666 ROMM RGB. Undo the toe and 1.8 transfer, then
                // use the ROMM primaries with the D50 reference white.
                double r = Linear(a/maximum), g = Linear(b/maximum), blue = Linear(c/maximum);
                StoreRgb(pixels, i, size, xyz(0.7976749*r + 0.1351917*g + 0.0313534*blue,
                    0.2880402*r + 0.7118741*g + 0.0000857*blue, 0.82521*blue));
                continue;
            }
            if (color == 18)
            {
                a /= maximum;
                b = (b*unit[1] - half[1])/(2*half[1] - 1);
                c = (c*unit[2] - half[2])/(2*half[2] - 1);
            }
            else
            {
                // Extended RGB uses black 384 and white 894 at ten bits.
                // For extended YCC only the luma carries the black offset.
                a = (a*unit[0]/half[0] - 0.75) * (256.0/255);
                b = (b*unit[1]/half[1] - (color == 20 ? 0.75 : 1)) * (256.0/255);
                c = (c*unit[2]/half[2] - (color == 20 ? 0.75 : 1)) * (256.0/255);
            }
            if (color != 20) (a,b,c) = InverseColor(a,b,c,false);
            WriteValue(pixels, i, size, Clip(a));
            WriteValue(pixels, i+1, size, Clip(b));
            WriteValue(pixels, i+2, size, Clip(c));
        }
    }

    // M.11.7.4. Enumerated parameters specify offsets in *native* sample
    // units. Normalizing a high-depth signal to bytes first biases neutrals.
    static bool Perceptual(uint color, Reader ep, byte[] pixels, int[] depths, int size)
    {
        bool jab = color == 19;
        double rl = 100, ol = 0, ra = jab ? 255 : 170, oa = Math.ScaleB(0.5, depths[1]);
        double rb = jab ? 255 : 200, ob = Math.ScaleB(jab ? 0.5 : 0.375, depths[2]);
        uint illuminant = 0x00443530;
        if (ep.Left != 0)
        {
            rl = ep.Long(); ol = ep.Long();
            ra = ep.Long(); oa = ep.Long();
            rb = ep.Long(); ob = ep.Long();
            if (!jab) illuminant = ep.Long();
        }
        double[]? white = illuminant switch
        {
            0x00443530 => [0.96422, 1, 0.82521], // D50
            0x00443635 => [0.95047, 1, 1.08883], // D65
            0x00443735 => [0.94972, 1, 1.22638], // D75
            0x00005341 => [1.09850, 1, 0.35585], // A
            0x00005343 => [0.98074, 1, 1.18232], // C
            0x00004632 => [0.99186, 1, 0.67393], // F2
            0x00004637 => [0.95041, 1, 1.08747], // F7
            0x00463131 => [1.00962, 1, 0.64350], // F11
            _ when illuminant >> 16 == 0x4354 => Temperature(illuminant & 65535),
            _ => null
        };
        if (white == null) return false;
        var convert = jab ? Jab() : Interpreter.JpxLab(white);
        int maximum = size == 1 ? 255 : 65535;
        ol /= (1L << depths[0])-1;
        oa /= (1L << depths[1])-1;
        ob /= (1L << depths[2])-1;
        for (int i = 0; i < pixels.Length/size; i += depths.Length)
        {
            uint rgb = convert((ReadValue(pixels, i, size)/(double)maximum - ol)*rl,
                (ReadValue(pixels, i+1, size)/(double)maximum - oa)*ra,
                (ReadValue(pixels, i+2, size)/(double)maximum - ob)*rb);
            StoreRgb(pixels, i, size, rgb);
        }
        return true;
    }

    // CIE daylight locus for daylight illuminants, Planckian polynomial
    // for the lower temperatures. Outside these fits try the next colour box.
    static double[]? Temperature(double t)
    {
        if (t is < 1667 or > 25000) return null;
        double r = 1000/t, x, y;
        if (t < 4000)
        {
            x = ((-0.2661239*r - 0.2343580)*r + 0.8776956)*r + 0.179910;
            y = t <= 2222 ? ((-1.1063814*x - 1.34811020)*x + 2.18555832)*x - 0.20219683 :
                ((-0.9549476*x - 1.37418593)*x + 2.09137015)*x - 0.16748867;
        }
        else
        {
            x = t <= 7000 ? ((-4.6070*r + 2.9678)*r + 0.09911)*r + 0.244063 :
                ((-2.0064*r + 1.9018)*r + 0.24748)*r + 0.237040;
            y = -3*x*x + 2.87*x - 0.275;
        }
        return [x/y, 1, (1-x-y)/y];
    }

    // Legacy CIEJab. Invert the CIECAM97s achromatic and opponent signals
    // for a fully adapted equal-energy white, average surround, LA = 20,
    // Yb/Yw = 0.2. The JPX colour box carries no viewing-condition fields.
    static Func<double, double, double, uint> Jab()
    {
        var xyz = Interpreter.JpxXyz([1,1,1]);
        double k4 = Math.Pow(1.0/101, 4);
        double fl = 20*k4 + 0.1*(1-k4)*(1-k4)*Math.Cbrt(100);
        double compressed = Math.Pow(fl, 0.73);
        double response = 1 + 40*compressed/(compressed+2);
        double exponent = 1/(0.69*(1 + Math.Sqrt(0.2)));
        double Invert(double value)
        {
            double v = Math.Clamp(value - 1, 0, 39.999);
            return Math.Pow(2*v/(40-v), 1/0.73)/fl;
        }
        return (j, a, b) =>
        {
            double signal = Math.Pow(Math.Clamp(j/100, 0, 1), exponent)*(3.05*response - 2.05) + 2.05;
            double r = Invert(signal/3.05 + 0.32145403*a + 0.20527441*b);
            double g = Invert(signal/3.05 - 0.63506771*a - 0.18602994*b);
            double blue = Invert(signal/3.05 - 0.15680684*a - 4.49037776*b);
            return xyz(1.91019683*r - 1.11212389*g + 0.201907957*blue,
                0.370950088*r + 0.629054257*g - 0.00000805514218*blue, blue);
        };
    }
}

sealed partial class Interpreter
{
    internal static Func<double, double, double, uint> JpxXyz(double[] white)
    {
        var convert = new CalibratedColor("CalRGB", white, [0,0,0], [], [], []);
        return (x,y,z) =>
        {
            var rgb = convert.LinearRgb(x, y, z, false);
            return Rgb(CalibratedColor.Encode(rgb.R), CalibratedColor.Encode(rgb.G), CalibratedColor.Encode(rgb.B));
        };
    }

    internal static Func<double, double, double, uint> JpxLab(double[] white)
    {
        var lab = new CalibratedColor("Lab", white, [0, 0, 0], [], [], [-65536, 65536, -65536, 65536]);
        return (l, a, b) => lab.Sample(l, a, b, false);
    }
}
