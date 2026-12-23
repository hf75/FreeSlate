using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>
/// The window of a chart sheet: on a gray ground a white page, the paper without its margins, in the middle of the window, and
/// in it the chart, five pixels at 100 percent from the page's edges whatever size its drawing gives it. (Measured with charts at
/// 126, 88 and 60 percent.)
/// </summary>
public sealed partial class SheetWindow
{
    bool zoomToFit;
    (int Revision, int Writes) paperKey;
    SheetPrint? paper;

    /// <summary>
    /// Whether the window of a chart sheet shows the chart as large as it has room for, at first what the sheet says
    /// (<see cref="SheetView.ZoomToFit"/>): <see cref="Zoom"/> is then the percentage that gives, and setting it ends it.
    /// </summary>
    public bool ZoomToFit
    {
        get => zoomToFit;
        set
        {
            if (value && Sheet.Kind != SheetKind.Chart)
                throw new InvalidOperationException("Only the chart of a chart sheet can be as large as the window.");
            if (zoomToFit && !value)
                zoom = Zoom;
            (zoomToFit, layout, pagesX, pagesY) = (value, null, 0, 0);
        }
    }

    /// <summary>The room a chart sheet's page leaves between its margins, in pixels at 100 percent.</summary>
    (double Width, double Height) ChartRoom
    {
        get
        {
            var key = (Sheet.Workbook.Revision, Sheet.Workbook.Parts.Writes);
            if (paper == null || paperKey != key)
                (paper, paperKey) = (new SheetPrint(Sheet), key);
            return (Math.Max(1, (paper.PageWidth - paper.Left - paper.Right) * 0.16), Math.Max(1, (paper.PageHeight - paper.Top - paper.Bottom) * 0.16));
        }
    }

    /// <summary>The whole percentage at which the page fits the window.</summary>
    int Fitting => ChartRoom is var (wide, high) ? (int)Math.Clamp(Math.Round(Math.Min(width / wide, height / high) * 9600 / dpi), 10, 400) : 100;

    /// <summary>Where the page and the chart on it lie in the window; one larger than the window is scrolled.</summary>
    (WindowRect Page, WindowRect Chart, double Scale) ChartPlace()
    {
        var (scale, room) = (Zoom * dpi / 9600, ChartRoom);
        var (wide, high) = (Math.Round(room.Width * scale), Math.Round(room.Height * scale));
        (pagesX, pagesY) = (Math.Clamp(pagesX, 0, (long)Math.Max(0, wide - width)), Math.Clamp(pagesY, 0, (long)Math.Max(0, high - height)));
        var page = new WindowRect(wide <= width ? Math.Floor((width - wide) / 2) : -pagesX, high <= height ? Math.Floor((height - high) / 2) : -pagesY, wide, high);
        var edge = Math.Round(5 * scale);
        return (page, new WindowRect(page.X + edge, page.Y + edge, Math.Max(1, wide - 2 * edge), Math.Max(1, high - 2 * edge)), scale);
    }

    /// <summary>The anchor of a chart sheet's chart; null for a sheet without one.</summary>
    SheetDrawings.Anchor? ChartAnchor => Device(Sheet.View).Drawings?.Anchors is { Count: > 0 } anchors ? anchors[0] : null;

    WindowHit ChartHit(double x, double y) =>
        ChartPlace().Chart.Contains(x, y) && ChartAnchor is { } anchor && Sheet.Drawings is var all && anchor.Index < all.Count ? new WindowHit(WindowPart.Drawing, default, all[anchor.Index]) : default;

    void PaintChart(PageScene scene, double point)
    {
        var (page, chart, scale) = ChartPlace();
        void Rect(double x, double y, double wide, double high, uint rgb) =>
            scene.Items.Add(new RectItem(x * point, y * point, wide * point, high * point, new Drawing.RgbColor((rgb >> 16 & 0xFF) / 255.0, (rgb >> 8 & 0xFF) / 255.0, (rgb & 0xFF) / 255.0)));
        // A line runs around the window.
        Rect(0, 0, width, height, Colors.GridLines);
        Rect(1, 1, width - 2, height - 2, Colors.ChartGround);
        Rect(page.X, page.Y, page.Width, page.Height, Colors.Ground);
        if (ChartAnchor is not { } anchor)
            return;
        var drawings = Device(Sheet.View).Drawings!;
        var drawn = drawings.Shown(anchor, paint, chart.Width / scale * 0.75, chart.Height / scale * 0.75, scale);
        var css = point * 96 / 72;
        scene.Items.Add(new TransformItem(Matrix.Translate(chart.X * css, chart.Y * css).Then(Matrix.Scale(scale * css, scale * css)), drawn));
        scene.Keeps = drawings.Pictures;
    }
}
