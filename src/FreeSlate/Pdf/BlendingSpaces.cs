using System.Numerics;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // Null represents the normal RGB preview. In another group, RGB slots in
    // the retained scene carry the group's actual additive components. A gray
    // sample is replicated, so separable modes act on that one component.
    BlendingSpace? blending;
    readonly Dictionary<(CalibratedColor Space, bool Compensate), BlendingSpace> blendSpaces = [];

    sealed class BlendingSpace
    {
        static readonly byte[] Identity = Table(x => x);
        static readonly byte[] Srgb = Table(CalibratedColor.Encode);
        static readonly byte[] Linear = Table(x => x <= 0.04045 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4));
        static readonly VectorTransfer EncodeDisplay = new(Srgb, Srgb, Srgb);
        public static readonly BlendingSpace Gray = new();
        public readonly CalibratedColor? Calibration;
        public readonly ProcessSpace? Native;

        public BlendingSpace(ProcessSpace native)
        {
            Native = native;
            Entering = new(Identity, Identity, Identity);
        }
        public readonly VectorTransfer? Luminance;
        public readonly VectorTransfer? Leaving;
        public readonly VectorTransfer Entering;
        readonly VectorTransfer? encode;

        static byte[] Table(Func<double, double> sample) => Enumerable.Range(0, 256)
            .Select(i => (byte)Math.Round(255 * Math.Clamp(sample(i / 255d), 0, 1))).ToArray();

        static VectorTransfer Powers(double[] gamma, bool inverse)
        {
            byte[] Curve(double g) => g == 1 ? Identity : Table(x => Math.Pow(x, inverse ? 1 / g : g));
            var a = Curve(gamma[0]);
            return gamma.Length == 1 ? new(a, a, a) : new(a, Curve(gamma[1]), Curve(gamma[2]));
        }

        static float[] Transform(Matrix4x4 matrix)
        {
            // System.Numerics uses row vectors. SVG and Skia use output rows.
            float[] values = [
                matrix.M11, matrix.M21, matrix.M31, 0, matrix.M41,
                matrix.M12, matrix.M22, matrix.M32, 0, matrix.M42,
                matrix.M13, matrix.M23, matrix.M33, 0, matrix.M43,
                0, 0, 0, 1, 0];
            if (values.Any(v => !float.IsFinite(v) || Math.Abs(v) > 1e6))
                throw new InvalidDataException("PDF group colour matrix out of range.");
            return values;
        }

        static Matrix4x4 Map(Vector3 x, Vector3 y, Vector3 z, Vector3 offset = default) =>
            new(x.X, x.Y, x.Z, 0, y.X, y.Y, y.Z, 0, z.X, z.Y, z.Z, 0, offset.X, offset.Y, offset.Z, 1);

        BlendingSpace()
        {
            Entering = new(Identity, Identity, Identity)
            {
                Matrix = Transform(Map(new(.30f), new(.59f), new(.11f)))
            };
        }

        public BlendingSpace(CalibratedColor space, bool compensate)
        {
            Calibration = space;
            Vector3 Basis(int axis, bool yOnly = false)
            {
                var xyz = space.Illuminated(axis == 1 ? 1 : 0, axis == 2 ? 1 : 0, axis == 3 ? 1 : 0);
                if (yOnly) return new((float)xyz.Y);
                var rgb = space.LinearRgb(xyz.X, xyz.Y, xyz.Z, compensate);
                return new((float)rgb.R, (float)rgb.G, (float)rgb.B);
            }

            // 11.5.3. Apply the source gamma to the *composite*, then use
            // CIE Y. The preview white adaptation and sRGB curve are excluded.
            var decode = Powers(space.Gamma, false);
            Luminance = decode with { Matrix = Transform(Map(Basis(1, true), Basis(2, true), Basis(3, true))) };
            var offset = Basis(0);
            var display = Map(Basis(1) - offset, Basis(2) - offset, Basis(3) - offset, offset);
            Leaving = decode with { Matrix = Transform(display) };
            Matrix4x4 reverse;
            if (space.Gray)
            {
                var y = Map(new(.2126729f), new(.7151522f), new(.0721750f));
                reverse = y;
            }
            else if (!Matrix4x4.Invert(display, out reverse))
                throw new InvalidDataException("Singular PDF group colour matrix.");
            Entering = new(Linear, Linear, Linear) { Matrix = Transform(reverse) };
            encode = Powers(space.Gamma, true);
        }

        public uint Sample(uint rgb)
        {
            if (Native != null) return rgb;
            if (Calibration == null)
            {
                uint gray = (30 * (rgb >> 16 & 255) + 59 * (rgb >> 8 & 255) + 11 * (rgb & 255) + 50) / 100;
                return (rgb & 0xff000000) | gray * 0x010101;
            }
            var m = Entering.Matrix!;
            float r = Linear[rgb >> 16 & 255], g = Linear[rgb >> 8 & 255], b = Linear[rgb & 255];
            uint Channel(int at, byte[] table) => table[(int)Math.Round(Math.Clamp(
                m[at]*r + m[at+1]*g + m[at+2]*b + m[at+4]*255, 0, 255))];
            return (rgb & 0xff000000) | Channel(0, encode!.Red) << 16 | Channel(5, encode.Green) << 8 |
                Channel(10, encode.Blue);
        }

        // A colour-space change is permitted at isolated group boundaries.
        // Leave the inner compositing operations together behind the filter.
        public static List<VectorMark> Convert(List<VectorMark> marks, BlendingSpace? source, BlendingSpace? target)
        {
            if (source == target || source?.Calibration is { } a && target?.Calibration is { } b && a.SameSpace(b))
                return marks;
            void Apply(VectorTransfer transfer) => marks = [new VectorGroup(marks) { Transfer = transfer }];
            if (source?.Leaving != null)
            {
                Apply(source.Leaving);
                Apply(EncodeDisplay);
            }
            if (target != null)
            {
                Apply(target.Entering);
                if (target.encode != null) Apply(target.encode);
            }
            return marks;
        }
    }

    uint ToBlend(uint rgb) => blending?.Sample(rgb) ?? rgb;

    object? GroupColor(object? space, Dict resources)
    {
        if (space is string name && !BuiltInSpace(name))
            space = Resource(resources, "ColorSpace", name) ?? name;
        var saved = colorResources;
        try
        {
            colorResources = file.Dictionary(resources.Get("ColorSpace"));
            return DefaultSpace(DeviceChannels(SpaceName(space))) ?? space;
        }
        finally { colorResources = saved; }
    }

    BlendingSpace? GroupSpace(object? space, bool componentOutput = false)
    {
        if (space == null || blending?.Native == NativeSpot) return blending;
        string name = SpaceName(space);
        bool plate = componentOutput || Device is { Process: true } or { Monochrome: true } && maskDepth == 0;
        if (name == "DeviceCMYK") return new(NativeCmyk);
        if (name == "ICCBased" && file.Dictionary(file.Array(space).ElementAtOrDefault(1)) is { } definition &&
            (ancestors.Inherited(definition) ?? Profile(definition)) is { } icc && Components(space) is 1 or 3 or 4)
            return new(new ProcessSpace(space,Components(space),definition,icc));
        if (name == "DeviceRGB" && (groupDepth > 0 || plate)) return new(NativeRgb);
        if (name == "DeviceGray") return groupDepth > 0 || plate ? new(NativeGray) : BlendingSpace.Gray;
        if (name is not ("CalGray" or "CalRGB")) return null;
        var calibration = Calibration(name, file.Dictionary(file.Array(space).ElementAtOrDefault(1)));
        var key = (calibration, blackPoint != BlackPointMode.Off && intent != "AbsoluteColorimetric");
        try
        {
            if (!blendSpaces.TryGetValue(key, out var saved))
            {
                if (blendSpaces.Count >= 4096) throw new InvalidDataException("PDF blending colour space limit.");
                blendSpaces[key] = saved = new(calibration,key.Item2);
            }
            return groupDepth > 0 || plate
                ? new(new ProcessSpace(space,Components(space),Calibrated:saved,Compensate:key.Item2)) : saved;
        }
        catch (InvalidDataException ex)
        {
            file.Warnings.Add(ex.Message + " Using the RGB preview.");
            return null;
        }
    }

    void InheritGroupColors(State child, BlendingSpace? previous)
    {
        if (blending == previous) return;
        var saved = colorResources;
        try
        {
            if (child.FillSource is { } fill)
            {
                colorResources = fill.Resources;
                child.Fill = Color(child.FillSpace, fill.Values);
            }
            if (child.StrokeSource is { } stroke)
            {
                colorResources = stroke.Resources;
                child.Stroke = Color(child.StrokeSpace, stroke.Values);
            }
        }
        finally { colorResources = saved; }
    }
}
