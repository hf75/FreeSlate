namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Image samples, tint functions and shadings share a space. Compile its
    // parameters once per page instead of reading PDF arrays at every pixel.
    readonly Dictionary<(string Name, Dict? Parameters), CalibratedColor> calibrated = [];

    CalibratedColor Calibration(string name, Dict? parameters)
    {
        if (calibrated.TryGetValue((name, parameters), out var saved)) return saved;
        double[] Read(string key, int length) =>
            file.Array(parameters?.Get(key)) is { } a && a.Length == length ? file.Numbers(a) : [];
        var white = Read("WhitePoint", 3);
        if (white is not [> 0, 1, > 0])
        {
            file.Warnings.Add("Invalid calibrated white point, assuming D50");
            white = [0.9642, 1, 0.8249];
        }
        var black = Read("BlackPoint", 3);
        if (black.Length != 3 || black.Where((v, i) => v < 0 || v >= white[i]).Any()) black = [0, 0, 0];
        var m = Read("Matrix", 9);
        if (m.Length == 0) m = [1,0,0, 0,1,0, 0,0,1];
        double[] gamma = name == "CalGray" ? [file.Num(parameters?.Get("Gamma"), 1)] : Read("Gamma", 3);
        if (gamma.Length == 0 || gamma.Any(v => v <= 0)) gamma = [1, 1, 1];
        var range = Read("Range", 4);
        if (range.Length == 0 || range[0] > range[1] || range[2] > range[3]) range = [-100, 100, -100, 100];
        return calibrated[(name, parameters)] = new(name, white, black, gamma, m, range);
    }

    sealed class CalibratedColor(string name, double[] white, double[] black, double[] gamma, double[] matrix, double[] range)
    {
        public double[] Range => range;

        // Linear Bradford adaptation (ICC.1, Annex E), from the declared
        // source white to the D65 white of the sRGB preview.
        static (double L, double M, double S) Bradford(double x, double y, double z) =>
            (0.8951*x + 0.2664*y - 0.1614*z, -0.7502*x + 1.7135*y + 0.0367*z, 0.0389*x - 0.0685*y + 1.0296*z);

        static (double L, double M, double S) Gains(double[] white)
        {
            var source = Bradford(white[0], white[1], white[2]);
            var target = Bradford(0.95047, 1, 1.08883);
            return source is { L: > 1e-8, M: > 1e-8, S: > 1e-8 }
                ? (target.L / source.L, target.M / source.M, target.S / source.S) : (1, 1, 1);
        }

        readonly (double L, double M, double S) gain = Gains(white);

        double Normalize(double v, int i) => white[i] * (v - black[i]) / (white[i] - black[i]);
        public static double Encode(double v) => v <= 0.0031308 ? 12.92 * v : 1.055 * Math.Pow(v, 1 / 2.4) - 0.055;
        public double[] Gamma => gamma;
        public bool Gray => name == "CalGray";
        public bool SameSpace(CalibratedColor other) => this == other ||
            (Gray == other.Gray && gamma.AsSpan().SequenceEqual(other.Gamma) &&
             white.AsSpan().SequenceEqual(other.White) && black.AsSpan().SequenceEqual(other.Black) &&
             matrix.AsSpan().SequenceEqual(other.Matrix));
        double[] White => white;
        double[] Black => black;
        double[] Matrix => matrix;

        // Y is evaluated in the declared source white, before adapting to the display.
        public (double X, double Y, double Z) Illuminated(double a, double b, double c) =>
            Gray ? (white[0] * a, a, white[2] * a) :
            (matrix[0]*a + matrix[3]*b + matrix[6]*c, matrix[1]*a + matrix[4]*b + matrix[7]*c,
                matrix[2]*a + matrix[5]*b + matrix[8]*c);

        public (double R, double G, double B) LinearRgb(double x, double y, double z, bool compensate)
        {
            var cones = compensate ? Bradford(Normalize(x, 0), Normalize(y, 1), Normalize(z, 2)) : Bradford(x, y, z);
            double l = cones.L * gain.L, m = cones.M * gain.M, s = cones.S * gain.S;
            x = 0.9869929*l - 0.1470543*m + 0.1599627*s;
            y = 0.4323053*l + 0.5183603*m + 0.0492912*s;
            z = -0.0085287*l + 0.0400428*m + 0.9684867*s;
            return (3.2404542*x - 1.5371385*y - 0.4985314*z,
                -0.9692660*x + 1.8760108*y + 0.0415560*z, 0.0556434*x - 0.2040259*y + 1.0572252*z);
        }

        public uint Sample(double a, double b, double c, bool compensate)
        {
            var rgb = LinearSample(a, b, c, compensate);
            return Rgb(Encode(rgb.R), Encode(rgb.G), Encode(rgb.B));
        }

        public (double R, double G, double B) LinearSample(double a, double b, double c, bool compensate)
        {
            if (name == "Lab")
            {
                static double Inv(double x) => x > 6.0/29 ? x*x*x : (x - 4.0/29) * 108/841;
                double l = (Math.Clamp(a, 0, 100) + 16) / 116;
                b = Math.Clamp(b, range[0], range[1]);
                c = Math.Clamp(c, range[2], range[3]);
                return LinearRgb(white[0] * Inv(l + b/500), Inv(l), white[2] * Inv(l - c/200), compensate);
            }
            a = Math.Pow(Math.Clamp(a, 0, 1), gamma[0]);
            if (!Gray)
            {
                b = Math.Pow(Math.Clamp(b, 0, 1), gamma[1]);
                c = Math.Pow(Math.Clamp(c, 0, 1), gamma[2]);
            }
            var xyz = Illuminated(a, b, c);
            return LinearRgb(xyz.X, xyz.Y, xyz.Z, compensate);
        }
    }
}
