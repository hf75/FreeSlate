using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

// The function IMAGE: a picture from the web as the value of a cell.
static partial class Functions
{
    static void RegisterImages() => Set("IMAGE", Image);

    /// <summary>
    /// IMAGE(source, alternative text, sizing, height, width). Measured with addresses the workbook keeps the picture of:
    /// what is behind the point of a sizing does not count (1.9 is 1), and it is 0 to 3; a height or a width is taken only with
    /// the sizing 3, which needs one of them that is not 0, and may not be negative; its place counts as given also where it is left
    /// empty (IMAGE(u,,0,,) is #VALUE!, IMAGE(u,,3,,40) as wide as 40 pixels). Numbers and logical values are alternative texts, too. Which
    /// addresses are taken and what else a cell shows is for <see cref="Workbook.PictureSource"/> to say.
    /// </summary>
    static Value Image(ref Args a)
    {
        var (source, description, sizing) = (a.Text(0), a.Text(1, ""), Math.Truncate(a.Number(2, 0)));
        var (height, width) = (a.Number(3, 0), a.Number(4, 0));
        if (a.Failed)
            return a.Failure;
        if (!(sizing is >= 0 and <= 3) || sizing == 3 != a.Count > 3 || height < 0 || width < 0 || sizing == 3 && height == 0 && width == 0)
            return Value.Of(RichMaker.NoPicture);
        return a.E.Book.Image(source, description, (PictureSizing)(int)sizing, a.Count > 3 ? height : null, a.Count > 4 ? width : null);
    }
}
