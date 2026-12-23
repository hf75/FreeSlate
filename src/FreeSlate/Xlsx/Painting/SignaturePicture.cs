using FreeSlate.Drawing;
using FreeSlate.Metafiles;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The picture of a line that nobody has signed yet, as Office draws one (measured from the metafile it keeps): 256 by 128
/// pixels of white, a line two pixels thick across it, a large X on it where the signature begins, and beneath who is to
/// sign and what that person is.
/// </summary>
static class SignaturePicture
{
    public const double Width = 256 * PictureText.Point, Height = 128 * PictureText.Point;

    public static byte[] Draw(Workbook book, string signer, string title)
    {
        const double Pt = PictureText.Point;
        var letters = new PictureText(book, "Segoe UI", 11);
        return MetafileWriter.Write(
        [
            new RectItem(0, 0, Width, Height, new RgbColor(1, 1, 1)),
            new RectItem(0, 75 * Pt, Width, 2 * Pt, RgbColor.Black),
            new PictureText(book, "Arial", 32).Line("X", 10, 68, RgbColor.Black),
            letters.Line(letters.Fitted(signer, 236), 10, 91, RgbColor.Black),
            letters.Line(letters.Fitted(title, 236), 10, 107, RgbColor.Black),
        ], Width, Height);
    }
}
