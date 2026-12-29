using System.Buffers.Binary;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;
using FreeSlate.Vba.Forms;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Vba.Dialogs;

/// <summary>A picture as it is drawn: its size in pixels, the token of its bytes, and its pixels where they are known, which one color can be taken out of.</summary>
sealed class FormPicture
{
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<VbaPicture, FormPicture> known = [];

    internal int Width { get; private init; }
    internal int Height { get; private init; }

    /// <summary>The name of the picture for a scene.</summary>
    internal string Source { get; private init; } = "";

    /// <summary>What keeps the picture for a scene that names it (see Pictures.Taken).</summary>
    internal object? Kept { get; private init; }

    /// <summary>The pixels, red, green, blue and alpha, of a bitmap or a GIF; null for others.</summary>
    internal (int Width, int Height, byte[] Rgba)? Pixels { get; private init; }

    /// <param name="picture">The picture.</param>
    /// <param name="fonts">The fonts of the dialog it is shown in, which the texts of a metafile are set in.</param>
    internal static FormPicture? Of(VbaPicture picture, BookFonts fonts) =>
        picture is { Kind: 0 } or { Width: <= 0 } or { Height: <= 0 } ? null : known.GetValue(picture, p => Read(p, fonts));

    static FormPicture Read(VbaPicture picture, BookFonts fonts)
    {
        var data = picture.Data.ToArray();
        var (width, height) = (Math.Max(1, FormSizes.PixelsOf(picture.Width)), Math.Max(1, FormSizes.PixelsOf(picture.Height)));
        (int, int, byte[])? pixels = null;
        var type = "image/png";
        try
        {
            if (data is [(byte)'B', (byte)'M', ..] && data.Length > 54 && BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(10)) is var bits && bits >= 54 && bits < data.Length)
                pixels = Dib.Decode(data.AsSpan(14, bits - 14), data.AsSpan(bits)) is { Rgba: { } rgba } decoded ? (decoded.Width, decoded.Height, rgba) : null;
            else if (Gif.IsGif(data))
                pixels = Gif.Decode(data);
            if (picture.Kind == 2)
                (data, type) = (System.Text.Encoding.UTF8.GetBytes(MetafileConverter.ToSvg(data, "p", width, fonts: fonts.Resolver) ?? throw new InvalidDataException()), "image/svg+xml");
            else if (pixels is var (wide, high, all))
                data = Png.Encode(wide, high, all);
            else if (data is [0xFF, 0xD8, ..])
                type = "image/jpeg";
        }
        catch (Exception e) when (e is InvalidDataException or IndexOutOfRangeException or ArgumentException or FormatException)
        {
            // What cannot be read is not drawn.
            return new FormPicture { Width = width, Height = height };
        }
        return new FormPicture { Width = width, Height = height, Source = Pictures.Keep(picture, type, data), Kept = Pictures.Taken(picture), Pixels = pixels };
    }
}

sealed partial class FormPainter
{
    /// <summary>More tiles than this are not drawn: a picture of one pixel on a large ground.</summary>
    const int MostTiles = 20_000;

    static FormPicture? PictureOf(FormControl control) => control.Picture is { } picture ? FormPicture.Of(picture, control.Site.Fonts) : null;

    /// <summary>
    /// The picture of a dialog, a frame, a page or an Image in its room: as large as it is, stretched (PictureSizeMode 1) or as large as it can be with its proportions (3), at a
    /// corner or in the middle (PictureAlignment), or repeated from there on (PictureTiling).
    /// </summary>
    void Picture(FormControl control, int x, int y, int wide, int high)
    {
        if (PictureOf(control) is not { Source.Length: > 0 } picture)
            return;
        var (w, h) = (Size(picture.Width), Size(picture.Height));
        if (control.PictureSizeMode == 1)
            (w, h) = (wide, high);
        else if (control.PictureSizeMode == 3)
        {
            var share = Math.Min(wide / (double)picture.Width, high / (double)picture.Height);
            (w, h) = ((int)Math.Round(picture.Width * share), (int)Math.Round(picture.Height * share));
        }
        if (w <= 0 || h <= 0)
            return;
        var (px, py) = control.PictureAlignment switch
        {
            0 => (x, y), 1 => (x + wide - w, y), 3 => (x, y + high - h), 4 => (x + wide - w, y + high - h),
            _ => (x + (int)Math.Floor((wide - w) / 2.0), y + (int)Math.Floor((high - h) / 2.0)),
        };
        if (!control.PictureTiling || control.PictureSizeMode != 0)
        {
            Image(picture, px, py, w, h);
            return;
        }
        // From the place it has alone, in all directions.
        var (startX, startY) = (px - (px - x + w - 1) / w * w, py - (py - y + h - 1) / h * h);
        if (((x + wide - startX) / w + 1L) * ((y + high - startY) / h + 1L) > MostTiles)
            return;
        for (var ty = startY; ty < y + high; ty += h)
        {
            for (var tx = startX; tx < x + wide; tx += w)
                Image(picture, tx, ty, w, h);
        }
    }

    /// <summary>A picture as it is; the places of image items are told in pixels of 96 per inch.</summary>
    void Image(FormPicture picture, int x, int y, int wide, int high)
    {
        var css = unit * 96 / 72;
        items.Add(new ImageItem(picture.Source, x * css, y * css, wide * css, high * css));
        keeps = SheetPainter.Kept(keeps, picture.Kept);
    }

    /// <summary>
    /// The picture on a button or beside a caption: the color of its lower left dot is not drawn, and where the control is off it is grey but for its white dots (measured).
    /// </summary>
    void Draw(FormControl control, FormPicture picture, int x, int y, int wide, int high)
    {
        if (wide <= 0 || high <= 0)
            return;
        if (picture.Pixels is not var (w, h, rgba) || w <= 0 || h <= 0)
        {
            if (picture.Source.Length > 0)
                Image(picture, x, y, wide, high);
            return;
        }
        var pixels = (byte[])rgba.Clone();
        var corner = (h - 1) * w * 4;
        var (red, green, blue) = (pixels[corner], pixels[corner + 1], pixels[corner + 2]);
        for (var i = 0; i + 3 < pixels.Length; i += 4)
        {
            if (!control.IsEnabled)
            {
                var isWhite = pixels[i] > 0xF0 && pixels[i + 1] > 0xF0 && pixels[i + 2] > 0xF0;
                (pixels[i], pixels[i + 1], pixels[i + 2]) = isWhite ? ((byte)0xFF, (byte)0xFF, (byte)0xFF) : ((byte)0xA0, (byte)0xA0, (byte)0xA0);
            }
            else if (pixels[i] == red && pixels[i + 1] == green && pixels[i + 2] == blue)
                pixels[i + 3] = 0;
        }
        items.Add(new BitmapItem(x * unit, y * unit, wide * unit, high * unit, w, h, pixels));
    }
}
