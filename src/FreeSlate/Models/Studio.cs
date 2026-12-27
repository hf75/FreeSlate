using System.Numerics;

namespace FreeSlate.Models;

/// <summary>
/// The light Office shows every model in: a studio (a room with windows all around), as reconstructed from PowerPoint's
/// pictures of mirror balls, and the curve it brings brightness to the screen by (see the catalog: picture.model3d). The
/// player's renderer has the same (Resources/model3d.js), whose data this one reads.
/// </summary>
static class Studio
{
    const int Width = 64, Height = 32;

    /// <summary>Shares of the light fitted to PowerPoint's pictures: the lights, the studio and the ambient light on dull surfaces, the lights' gleam on what is no metal.</summary>
    public const float Lights = 0.9677f, Room = 0.1760f, Ambient = 0.6133f, Gleam = 0.9559f, Glow = 0.5f;

    static readonly float[] Rough = [0, 0.1f, 0.2f, 0.3f, 0.4f, 0.5f, 0.65f, 0.8f, 1];

    sealed record Made(Vector3[][] Levels, Vector3[] Irradiance, Vector2[] Split);

    static readonly Lazy<Made> made = new(Make);

    static Made Make()
    {
        var script = PptxConverter.Models.Value;
        var from = script.IndexOf("rgbe: '", StringComparison.Ordinal) + 7;
        var raw = Convert.FromBase64String(script[from..script.IndexOf('\'', from)]);
        const int n = Width * Height;
        var (light, ways, solid) = (new Vector3[n], new Vector3[n], new float[n]);
        for (var i = 0; i < n; i++)
        {
            var (down, around) = ((i / Width + 0.5) / Height * Math.PI, (i % Width + 0.5) / Width * 2 * Math.PI - Math.PI);
            ways[i] = new((float)(Math.Sin(down) * Math.Sin(around)), (float)Math.Cos(down), (float)(Math.Sin(down) * Math.Cos(around)));
            solid[i] = (float)(2 * Math.PI / Width * Math.PI / Height * Math.Sin(down));
            light[i] = new Vector3(raw[4 * i], raw[4 * i + 1], raw[4 * i + 2]) * MathF.Pow(2, raw[4 * i + 3] - 136);
        }

        // What surfaces that are not smooth throw back: the light around the mirrored direction, the wider the rougher.
        var levels = Rough.Select(rough =>
        {
            if (rough == 0)
                return light;
            var (level, a2) = (new Vector3[n], rough * rough * rough * rough);
            for (var i = 0; i < n; i++)
            {
                var (sum, all) = (Vector3.Zero, 0f);
                for (var j = 0; j < n; j++)
                {
                    var cos = Vector3.Dot(ways[i], ways[j]);
                    if (cos <= 0)
                        continue;
                    var d = (1 + cos) / 2 * (a2 - 1) + 1;
                    var weight = a2 / (d * d) * cos * solid[j];
                    (sum, all) = (sum + weight * light[j], all + weight);
                }
                level[i] = sum / all;
            }
            return level;
        }).ToArray();

        // What dull surfaces get from all around, by spherical harmonics of the second order.
        float[] band = [MathF.PI, 2 * MathF.PI / 3, 2 * MathF.PI / 3, 2 * MathF.PI / 3, MathF.PI / 4, MathF.PI / 4, MathF.PI / 4, MathF.PI / 4, MathF.PI / 4];
        var irradiance = new Vector3[9];
        for (var i = 0; i < n; i++)
        {
            for (var k = 0; k < 9; k++)
                irradiance[k] += Harmonic(k, ways[i]) * solid[i] * band[k] * light[i];
        }
        return new(levels, irradiance, Splits());
    }

    static float Harmonic(int k, Vector3 v) => k switch
    {
        0 => 0.282095f,
        1 => 0.488603f * v.Y,
        2 => 0.488603f * v.Z,
        3 => 0.488603f * v.X,
        4 => 1.092548f * v.X * v.Y,
        5 => 1.092548f * v.Y * v.Z,
        6 => 0.315392f * (3 * v.Z * v.Z - 1),
        7 => 1.092548f * v.X * v.Z,
        _ => 0.546274f * (v.X * v.X - v.Y * v.Y),
    };

    const int Table = 32;

    /// <summary>The two shares of what a glossy surface throws back (B. Karis' split sum), by the angle one looks at it and its roughness.</summary>
    static Vector2[] Splits()
    {
        const int samples = 512;
        var table = new Vector2[Table * Table];
        for (var j = 0; j < Table; j++)
        {
            var a = Math.Pow((j + 0.5) / Table, 2);
            var k = a / 2;
            for (var i = 0; i < Table; i++)
            {
                var nv = (i + 0.5) / Table;
                var vx = Math.Sqrt(1 - nv * nv);
                var (one, two) = (0.0, 0.0);
                for (var s = 0u; s < samples; s++)
                {
                    var bits = s;
                    bits = bits << 16 | bits >> 16;
                    bits = (bits & 0x55555555) << 1 | (bits & 0xAAAAAAAA) >> 1;
                    bits = (bits & 0x33333333) << 2 | (bits & 0xCCCCCCCC) >> 2;
                    bits = (bits & 0x0F0F0F0F) << 4 | (bits & 0xF0F0F0F0) >> 4;
                    bits = (bits & 0x00FF00FF) << 8 | (bits & 0xFF00FF00) >> 8;
                    var (phi, e) = (2 * Math.PI * (s + 0.5) / samples, bits / 4294967296.0);
                    var hz = Math.Sqrt((1 - e) / (1 + (a * a - 1) * e));
                    var hx = Math.Sqrt(1 - hz * hz) * Math.Cos(phi);
                    var vh = vx * hx + nv * hz;
                    var nl = 2 * vh * hz - nv;
                    if (nl <= 0)
                        continue;
                    var g = nl / (nl * (1 - k) + k) * (nv / (nv * (1 - k) + k)) * vh / (hz * nv);
                    var fresnel = Math.Pow(1 - Math.Clamp(vh, 0, 1), 5);
                    (one, two) = (one + (1 - fresnel) * g, two + fresnel * g);
                }
                table[j * Table + i] = new((float)(one / samples), (float)(two / samples));
            }
        }
        return table;
    }

    /// <summary>The light a dull surface gets that looks this way.</summary>
    public static Vector3 Falling(Vector3 way)
    {
        var parts = made.Value.Irradiance;
        var sum = Vector3.Zero;
        for (var k = 0; k < 9; k++)
            sum += Harmonic(k, way) * parts[k];
        return sum;
    }

    /// <summary>The light that comes from a direction, as a surface of this roughness mirrors it.</summary>
    public static Vector3 Mirrored(Vector3 way, float rough)
    {
        var k = 0;
        for (var i = 1; i < Rough.Length - 1; i++)
            k = rough >= Rough[i] ? i : k;
        var t = Math.Clamp((rough - Rough[k]) / (Rough[k + 1] - Rough[k]), 0, 1);
        var (x, y) = ((MathF.Atan2(way.X, way.Z) / (2 * MathF.PI) + 0.5f) * Width - 0.5f, Math.Clamp(MathF.Acos(Math.Clamp(way.Y, -1, 1)) / MathF.PI * Height, 0.5f, Height - 0.5f) - 0.5f);
        var (x0, y0) = ((int)MathF.Floor(x), (int)MathF.Floor(y));
        var (fx, fy) = (x - x0, y - y0);
        var (left, right, top, bottom) = ((x0 + Width) % Width, (x0 + 1 + Width) % Width, y0 * Width, Math.Min(y0 + 1, Height - 1) * Width);
        Vector3 Of(Vector3[] level) => Vector3.Lerp(Vector3.Lerp(level[top + left], level[top + right], fx), Vector3.Lerp(level[bottom + left], level[bottom + right], fx), fy);
        return Vector3.Lerp(Of(made.Value.Levels[k]), Of(made.Value.Levels[k + 1]), t);
    }

    public static Vector2 Split(float straight, float rough)
    {
        var (x, y) = (Math.Clamp(straight * Table - 0.5f, 0, Table - 1), Math.Clamp(rough * Table - 0.5f, 0, Table - 1));
        var (x0, y0) = ((int)x, (int)y);
        var (x1, y1, table) = (Math.Min(x0 + 1, Table - 1), Math.Min(y0 + 1, Table - 1), made.Value.Split);
        return Vector2.Lerp(Vector2.Lerp(table[y0 * Table + x0], table[y0 * Table + x1], x - x0), Vector2.Lerp(table[y1 * Table + x0], table[y1 * Table + x1], x - x0), y - y0);
    }

    /// <summary>How much of the studio a surface that is no metal mirrors, by its roughness.</summary>
    public static float Gloss(float rough) => 0.3312f + (1 - 0.3312f) * MathF.Pow(rough, 1.7967f);

    /// <summary>Brightness as the screen gets it, from 0 to 1.</summary>
    public static Vector3 Shown(Vector3 light)
    {
        static float Of(float u) => u <= 0 ? 0 : 1 - MathF.Exp(-(2.35803f * MathF.Pow(u, 0.6663f) + 1.88575f * u));
        return new(Of(light.X), Of(light.Y), Of(light.Z));
    }

    public static float Linear(float shown) => shown <= 0.04045f ? shown / 12.92f : MathF.Pow((shown + 0.055f) / 1.055f, 2.4f);
}
