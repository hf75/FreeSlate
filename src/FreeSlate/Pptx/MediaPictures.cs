using FreeSlate.Metafiles;

namespace FreeSlate.Pptx;

/// <summary>The pictures a film and a sound are shown by on a slide while they do not play, where the one who takes them in gives none: a dark screen with a triangle in a ring, a loudspeaker.</summary>
static class MediaPictures
{
    /// <summary>A screen in the proportions of a film.</summary>
    public static byte[] Film(double width, double height)
    {
        var scale = 640 / Math.Max(width, height);
        var (wide, high) = (Math.Max(1, (int)Math.Round(width * scale)), Math.Max(1, (int)Math.Round(height * scale)));
        var size = Math.Min(wide, high) * 0.17;
        return Draw(wide, high, (x, y) =>
        {
            var (across, down) = ((x - wide / 2.0) / size, (y - high / 2.0) / size);
            var away = Math.Sqrt(across * across + down * down);
            // The triangle stands a little to the right, its middle in the ring's.
            var isLight = away is >= 0.9 and <= 1 || across >= -0.28 && across <= 0.5 && Math.Abs(down) <= (0.5 - across) * 0.58;
            var shade = (byte)(52 - 28 * y / high);
            return isLight ? ((byte)236, (byte)240, (byte)244, (byte)255) : (shade, (byte)(shade + 4), (byte)(shade + 9), (byte)255);
        });
    }

    /// <summary>A loudspeaker on nothing.</summary>
    public static byte[] Sound()
    {
        const int Size = 192;
        return Draw(Size, Size, (x, y) =>
        {
            (x, y) = (x / Size, y / Size);
            var isBody = x is >= 0.12 and <= 0.30 && Math.Abs(y - 0.5) <= 0.15 || x is > 0.30 and <= 0.52 && Math.Abs(y - 0.5) <= 0.15 + (x - 0.30) * 0.95;
            var (across, down) = (x - 0.50, y - 0.5);
            var away = Math.Sqrt(across * across + down * down);
            var isWave = across > 0 && Math.Abs(down) <= across * 1.05 && (Math.Abs(away - 0.17) <= 0.025 || Math.Abs(away - 0.28) <= 0.025 || Math.Abs(away - 0.39) <= 0.025);
            return isBody || isWave ? ((byte)70, (byte)84, (byte)99, (byte)255) : default;
        });
    }

    /// <summary>A picture of colors given for places, each dot the mean of sixteen.</summary>
    static byte[] Draw(int width, int height, Func<double, double, (byte R, byte G, byte B, byte A)> color)
    {
        var dots = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                var (r, g, b, a) = (0, 0, 0, 0);
                for (var k = 0; k < 16; k++)
                {
                    var dot = color(x + (k % 4 + 0.5) / 4, y + (k / 4 + 0.5) / 4);
                    (r, g, b, a) = (r + dot.R * dot.A, g + dot.G * dot.A, b + dot.B * dot.A, a + dot.A);
                }
                var at = (y * width + x) * 4;
                if (a > 0)
                    (dots[at], dots[at + 1], dots[at + 2], dots[at + 3]) = ((byte)((r + a / 2) / a), (byte)((g + a / 2) / a), (byte)((b + a / 2) / a), (byte)((a + 8) / 16));
            }
        }
        return Png.Encode(width, height, dots);
    }
}
