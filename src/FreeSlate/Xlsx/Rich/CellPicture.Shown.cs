using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx;

public sealed partial class CellPicture
{
    (string Source, double Width, double Height)? shown;
    bool looked;

    /// <summary>
    /// The picture as a scene names it (see Rendering.Pictures; Pictures.Taken keeps it) and its size in pixels; null for
    /// one without data or in a format the engine cannot draw.
    /// </summary>
    internal (string Source, double Width, double Height)? Shown
    {
        get
        {
            lock (this)
            {
                if (looked)
                    return shown;
                looked = true;
                if (Data is not { } data || Size is not { Width: > 0, Height: > 0 } own || Drawable(data) is not { } drawn)
                    return null;
                shown = (Pictures.Keep(this, drawn.Type, drawn.Bytes), own.Width, own.Height);
                return shown;
            }
        }
    }

    /// <summary>The media type of a picture's file, what it begins with telling it, and its bytes; TIFF and JPEG XR as PNG or JPEG, which browsers show, and others in Office's colors (see Html.ShownColors).</summary>
    static (string Type, byte[] Bytes)? Drawable(byte[] data)
    {
        if (Ico.IsIco(data))
            return Ico.ToPng(data) is { } icon ? ("image/png", icon) : null;
        if (Tiff.IsTiff(data))
            return Tiff.ToWeb(data);
        if (JpegXr.IsJpegXr(data))
            return JpegXr.ToPng(data) is { } png ? ("image/png", png) : null;
        if (ShownColors.Of(data) is { } shown)
            return ("image/png", shown);
        return data switch
        {
            [0x89, 0x50, 0x4E, 0x47, ..] => ("image/png", data),
            [0xFF, 0xD8, 0xFF, ..] => ("image/jpeg", data),
            [0x47, 0x49, 0x46, 0x38, ..] => ("image/gif", data),
            [0x42, 0x4D, ..] => ("image/bmp", data),
            [0x52, 0x49, 0x46, 0x46, _, _, _, _, 0x57, 0x45, 0x42, 0x50, ..] => ("image/webp", data),
            _ => null,
        };
    }

    /// <summary>
    /// The size of a WebP picture by the first chunk of its file (RFC 9649): the canvas of an extended one, the image of a
    /// lossless one, or the frame of a lossy one.
    /// </summary>
    static (double Width, double Height) WebpSize(byte[] data)
    {
        if (data is not [0x52, 0x49, 0x46, 0x46, _, _, _, _, 0x57, 0x45, 0x42, 0x50, ..] || data.Length < 30)
            return default;
        int At(int place, int count)
        {
            var value = 0;
            for (var k = count - 1; k >= 0; k--)
                value = value << 8 | data[place + k];
            return value;
        }
        return (data[12], data[13], data[14], data[15]) switch
        {
            ((byte)'V', (byte)'P', (byte)'8', (byte)'X') => (At(24, 3) + 1, At(27, 3) + 1),
            ((byte)'V', (byte)'P', (byte)'8', (byte)'L') when data[20] == 0x2F => ((At(21, 2) & 0x3FFF) + 1, (At(22, 3) >> 6 & 0x3FFF) + 1),
            ((byte)'V', (byte)'P', (byte)'8', (byte)' ') when data[23] == 0x9D && data[24] == 0x01 && data[25] == 0x2A => (At(26, 2) & 0x3FFF, At(28, 2) & 0x3FFF),
            _ => default,
        };
    }
}
