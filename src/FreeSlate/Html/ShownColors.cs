using System.Buffers.Binary;
using FreeSlate.Metafiles;
using FreeSlate.Pdf;

namespace FreeSlate.Html;

/// <summary>
/// Pictures whose colors Office shows otherwise than browsers and other viewers do (measured with ten pictures in PowerPoint's
/// rendering and Word's print; catalog: picture.formats).
/// </summary>
static class ShownColors
{
    /// <summary>The picture with the colors Office shows, or null where its own bytes show them.</summary>
    public static byte[]? Of(byte[] data) => data is [0x89, 0x50, 0x4E, 0x47, ..] ? Png(data) : data is [0xFF, 0xD8, ..] ? Jpeg(data) : null;

    /// <summary>
    /// A PNG picture without the gamma it was made for: Office shows the samples as they stand, color profiles aside, where viewers
    /// lighten a picture made for a gamma of 1.8 (gAMA 0.5556).
    /// </summary>
    static byte[]? Png(byte[] data)
    {
        var drop = new List<(int From, int Length)>();
        var gamma = 0;
        for (var at = 8; at + 12 <= data.Length;)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(at));
            if (length < 0 || length > data.Length - at - 12)
                return null;
            var name = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at + 4));
            // IDAT, or sRGB or iCCP, which come before a gamma's word.
            if (name is 0x49444154)
                break;
            if (name is 0x73524742 or 0x69434350)
                return null;
            if (name is 0x67414D41 or 0x6348524D)
                drop.Add((at, length + 12));
            if (name is 0x67414D41 && length == 4)
                gamma = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(at + 8));
            at += length + 12;
        }
        // What an sRGB picture says of itself changes nothing.
        if (gamma == 0 || drop.Count == 1 && Math.Abs(gamma - 45455) <= 5)
            return null;
        var kept = new MemoryStream(data.Length);
        var from = 0;
        foreach (var (start, length) in drop)
        {
            kept.Write(data, from, start - from);
            from = start + length;
        }
        kept.Write(data, from, data.Length - from);
        return kept.ToArray();
    }

    /// <summary>A JPEG picture of four inks as a PNG in the colors Office prints them in (see Cmyk), its own profile not counting.</summary>
    static byte[]? Jpeg(byte[] data)
    {
        if (Dct.Describe(data) is not { Count: 4, Width: > 0, Height: > 0 })
            return null;
        return PicturePixels.Decode(data) is var (width, height, rgba) ? Metafiles.Png.Encode(width, height, rgba) : null;
    }
}
