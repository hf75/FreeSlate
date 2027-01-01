using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// Where the letters of turned texts stand in the window (measured with eight fonts at ten sizes from 7 to 20 points, upright and slanted ones at 75, 100, 130
/// and 200 percent: Windows' own pictures of the texts laid over Excel's).
/// </summary>
sealed partial class ScreenPainter
{
    /// <summary>
    /// Turned letters stand in their line as lying ones do: as far above its bottom as the zoom makes the gap of 100 percent, however much more or less of it the
    /// line of the font at the zoom would take. The smallest ones take a pixel more above, as those of the headings do.
    /// </summary>
    protected override (int Over, int Under) TurnedSpare(List<Laid> laid, int line)
    {
        var (above, below, gap) = (0, 0, 0);
        foreach (var run in laid)
        {
            var font = run.Run.Font;
            var own = Screen.ZoomedParts(font);
            (above, below) = (Math.Max(above, own.Above + (Screen.FontPixels(font.Size) < 8 ? 1 : 0)), Math.Max(below, own.Below));
            gap = Math.Max(gap, Screen.Gap(font) + 1);
        }
        var under = gap - 3 - below;
        return (line - above - below - under, under);
    }

    protected override bool WholeTurns(List<Laid> laid) => laid.TrueForAll(Small);

    /// <summary>
    /// Windows cannot turn the bitmap font that Excel draws texts below 8 points with, and takes Arial in its place; the text is laid out with the widths and the
    /// height of the bitmap font. Letters another font lends and symbols keep theirs.
    /// </summary>
    protected override Laid TurnedLetters(Laid laid) => Small(laid) && ReferenceEquals(laid.Resolved.Data, Resolved(laid.Run.Font).Data) ? laid with { Resolved = Arial(laid) } : laid;

    protected override FontData TurnedFont(Laid laid) => Small(laid) ? Arial(laid).Data : base.TurnedFont(laid);

    bool Small(Laid laid) => Math.Max(laid.Pixels, Screen.FontPixels(laid.Run.Font.Size)) < ScreenDevice.Small;

    ResolvedFont Arial(Laid laid) => Screen.Sheet.Workbook.Faces.Font("Arial", 2, laid.Run.Font.Bold, laid.Run.Font.Italic);
}
