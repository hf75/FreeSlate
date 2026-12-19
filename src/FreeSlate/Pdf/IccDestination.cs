namespace FreeSlate.Pdf;

internal sealed partial class IccProfile
{
    readonly MultiProcess? inverseFloat;
    readonly Pipeline? inverseLut;
    readonly double[]? inverseMatrix;
    readonly double[][]? inverseCurves;
    readonly (double X, double Y, double Z) whiteInverse = (1,1,1);

    static double[] Invert(double[] m)
    {
        double a = m[0], b = m[1], c = m[2], d = m[3], e = m[4], f = m[5], g = m[6], h = m[7], i = m[8];
        double det = a*(e*i - f*h) - b*(d*i - f*g) + c*(d*h - e*g);
        if (Math.Abs(det) < 1e-12) throw new InvalidDataException("Singular ICC matrix.");
        return [(e*i - f*h)/det, (c*h - b*i)/det, (b*f - c*e)/det,
                (f*g - d*i)/det, (a*i - c*g)/det, (c*d - a*f)/det,
                (d*h - e*g)/det, (b*g - a*h)/det, (a*e - b*d)/det];
    }

    // Sample a monotone curve once, then invert by a linear pass. Denser
    // sampling near black avoids accuracy loss from interpolating inverse
    // gamma in uniformly spaced output-light values.
    static double[] MakeInverse(Curve curve)
    {
        const int steps = 16384;
        var table = new double[steps+1];
        double a = curve.Apply(0);
        int next = 0;
        for (int j = 1; j <= steps; j++)
        {
            double b = curve.Apply(j/(double)steps);
            if (!double.IsFinite(b) || b < a - 0.0001)
                throw new InvalidDataException("Non-monotone ICC destination curve.");
            while (next <= steps && next*(double)next <= b*steps*steps)
            {
                double target = next*(double)next/(steps*steps);
                table[next++] = (j-1 + (a < b ? Unit((target-a)/(b-a)) : 0))/steps;
            }
            a = b;
        }
        if (next == 0 || a <= curve.Apply(0)) throw new InvalidDataException("Constant ICC destination curve.");
        table.AsSpan(next).Fill(1);
        return table;
    }

    double DeviceCurve(int channel, double v)
    {
        var table = inverseCurves![channel];
        double pos = Math.Sqrt(Unit(v)) * (table.Length-1);
        int index = Math.Min((int)pos,table.Length-2);
        return table[index]+(table[index+1]-table[index])*(pos-index);
    }

    // ISO 18619, 4.2.5. Pass a D50 shadow ramp through the actual device
    // and measure it with the relative colorimetric forward transform. A
    // straight middle section preserves the relative local-black estimate.
    double DestinationBlack(ReadOnlyMemory<byte> data, string intent, double estimate)
    {
        bool relative = intent == "RelativeColorimetric";
        var measure = relative ? this : new IccProfile(data,channels,"RelativeColorimetric",false,false);
        double ka = 0, kb = 0;
        if (relative && channels != 4 && !labSource)
        {
            var black = new double[channels];
            var low = ToPcs(black,null);
            Array.Fill(black,1);
            var high = ToPcs(black,null);
            var initial = high.Y < low.Y ? high : low;
            double f = LabAxis(initial.Y);
            ka = Math.Clamp(500*(LabAxis(initial.X/WhiteX)-f),-50,50);
            kb = Math.Clamp(200*(f-LabAxis(initial.Z/WhiteZ)),-50,50);
        }
        var device = new double[channels];
        Span<double> ramp = stackalloc double[256];
        for (int i = 0; i < ramp.Length; i++)
        {
            double t = i/255d, f = (100*t+16)/116;
            var input = (WhiteX*InvLab(f+(1-t)*ka/500), InvLab(f), WhiteZ*InvLab(f-(1-t)*kb/200));
            FromPcs(input, device);
            ramp[i] = 116*LabAxis(measure.ToPcs(device,null).Y) - 16;
        }
        for (int i = 254; i >= 0; i--) ramp[i] = Math.Min(ramp[i],ramp[i+1]);
        double dark = ramp[0], span = ramp[255]-dark;
        if (!(span > 1e-10)) return 0;
        bool straight = relative;
        int n = 0;
        double sx = 0, sx2 = 0, sx3 = 0, sx4 = 0, sy = 0, sxy = 0, sx2y = 0;
        for (int i = 0; i < ramp.Length; i++)
        {
            double x = i*(100d/255), y = (ramp[i]-dark)/span;
            if (x > dark + span*0.2 && Math.Abs(x-ramp[i]) >= 4) straight = false;
            if (relative ? y is < .1 or >= .5 : y is < .03 or >= .25) continue;
            n++;
            sx += x;
            sx2 += x*x;
            sx3 += x*x*x;
            sx4 += x*x*x*x;
            sy += y;
            sxy += x*y;
            sx2y += x*x*y;
        }
        if (straight) return estimate;
        if (n < 3) return 0;
        // Solve for a and b after removing the constant from the normal
        // equations of y = ax² + bx + c. Select the increasing root.
        double xx = sx2 - sx*sx/n, xq = sx3 - sx*sx2/n, qq = sx4 - sx2*sx2/n;
        double xy = sxy - sx*sy/n, qy = sx2y - sx2*sy/n;
        double determinant = xx*qq - xq*xq;
        if (!(determinant > 0)) return 0;
        double a = (qy*xx - xy*xq)/determinant;
        double b = (xy*qq - qy*xq)/determinant;
        double c = (sy - a*sx2 - b*sx)/n;
        double delta = b*b-4*a*c;
        double l = Math.Abs(a) < 1e-10 ? (Math.Abs(b) > 1e-15 ? -c/b : 0)
            : delta > 0 ? (Math.Sqrt(delta)-b)/(2*a) : 0;
        return InvLab((Math.Clamp(l,0,50)+16)/116);
    }

    static double LabAxis(double t) => t > 216d/24389 ? Math.Cbrt(t) : (841d/108)*t + 4d/29;

    internal static (double X, double Y, double Z) SrgbPcs(double r, double g, double b)
    {
        static double Decode(double v) => v <= 0.04045 ? Unit(v)/12.92 : Math.Pow((Unit(v)+0.055)/1.055, 2.4);
        return LinearPcs(Decode(r), Decode(g), Decode(b));
    }

    internal static (double X, double Y, double Z) LinearPcs(double r, double g, double b) =>
        (0.436041*r + 0.385113*g + 0.143046*b, 0.222485*r + 0.716905*g + 0.060610*b,
            0.013920*r + 0.097067*g + 0.713913*b);

    internal (double X, double Y, double Z) Pcs(double[] values, double[]? ranges = null)
    {
        if (values.Length < channels) throw new InvalidDataException("Missing ICC source components.");
        var (x,y,z) = ToPcs(values,ranges);
        if (blackScale != 1)
        {
            x = x * blackScale + (1 - blackScale) * WhiteX;
            y = y * blackScale + (1 - blackScale);
            z = z * blackScale + (1 - blackScale) * WhiteZ;
        }
        return (x*scaleX, y*scaleY, z*scaleZ);
    }

    internal void FromPcs((double X, double Y, double Z) pcs, Span<double> target)
    {
        if (target.Length < channels) throw new ArgumentException("ICC destination sample is too short.");
        double x = pcs.X*whiteInverse.X, y = pcs.Y*whiteInverse.Y, z = pcs.Z*whiteInverse.Z;
        if (blackScale != 1)
        {
            x = WhiteX+(x-WhiteX)/blackScale;
            y = 1+(y-1)/blackScale;
            z = WhiteZ+(z-WhiteZ)/blackScale;
        }
        if (inverseMatrix is { } m)
        {
            for (int i = 0; i < 3; i++)
                target[i] = DeviceCurve(i, m[3*i]*x + m[3*i+1]*y + m[3*i+2]*z);
            return;
        }
        if (inverseCurves != null)
        {
            target[0] = DeviceCurve(0, labPcs ? (116*LabAxis(y)-16)/100 : y);
            return;
        }

        Span<double> values = stackalloc double[MultiProcess.MaxChannels];
        if (labPcs)
        {
            double f = LabAxis(y);
            values[0] = 116*f - 16;
            values[1] = 500*(LabAxis(x / WhiteX)-f);
            values[2] = 200*(f-LabAxis(z / WhiteZ));
        }
        else { values[0] = x; values[1] = y; values[2] = z; }
        if (inverseFloat != null)
        {
            if (!inverseFloat.Transform(values)) throw new InvalidDataException("Invalid ICC destination data.");
        }
        else if (inverseLut != null)
        {
            if (labPcs)
            {
                double scale = inverseLut.LegacyLab ? 65280d/65535 : 1;
                values[0] *= scale/100;
                values[1] = (values[1]+128)*scale/255;
                values[2] = (values[2]+128)*scale/255;
            }
            else
            {
                inverseLut.XyzInput(values);
                for (int i = 0; i < 3; i++) values[i] *= 32768d/65535;
            }
            for (int i = 0; i < 3; i++) values[i] = inverseLut.Input[i].Apply(values[i]);
            inverseLut.Transform(values,labPcs);
            if (labSource)
            {
                double scale = inverseLut.LegacyLab ? 65535d/65280 : 1;
                values[0] *= 100*scale;
                values[1] = 255*scale*values[1]-128;
                values[2] = 255*scale*values[2]-128;
            }
        }
        else throw new InvalidOperationException("No ICC destination transform.");
        for (int i = 0; i < channels; i++)
            target[i] = labSource ? Math.Clamp(values[i],i == 0 ? 0 : -128,i == 0 ? 100 : 127) : Unit(values[i]);
    }
}
