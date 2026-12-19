using System.Globalization;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    PdfViewTarget? pendingDestination;
    IReadOnlyList<PdfViewTarget> pendingPrefix = [];
    double? pdfViewZoom;
    bool adjustingZoom;
    string ZoomExpression => pdfViewZoom?.ToString("R",CultureInfo.InvariantCulture) ??
                             Zooms[Math.Max(0,ZoomBox.SelectedIndex)];

    // An explicit destination may select a zoom for which the toolbar has
    // no preset. Keep the user's last preset for opening other documents.
    void ShowPdfZoom(double zoom)
    {
        if (view == null || !IsPdf(view.Path) || !double.IsFinite(zoom) || zoom is < .05 or > 64) return;
        pdfViewZoom = zoom;
        ScalePdf(zoom);
        adjustingZoom = true;
        try
        {
            ZoomBox.PlaceholderText = $"{zoom*100:0.##} %";
            ZoomBox.SelectedIndex = -1;
        }
        finally { adjustingZoom = false; }
    }

    void ForgetDestination()
    {
        pendingDestination = null;
        pendingPrefix = [];
        if (pdfViewZoom == null) return;
        pdfViewZoom = null;
        adjustingZoom = true;
        try
        {
            ZoomBox.PlaceholderText = null;
            ZoomBox.SelectedIndex = Math.Clamp(settings.Zoom,0,Zooms.Length-1);
        }
        finally { adjustingZoom = false; }
    }

    async Task NavigatePdfAsync(PdfViewTarget target,IReadOnlyList<PdfViewTarget>? prefix = null)
    {
        if (view == null || !IsPdf(view.Path)) return;
        if (view.Scenes != null) ScenePages.Navigate(target, ShowPdfZoom,prefix);
        else if (scripted)
        {
            var steps = prefix == null ? "" : string.Join(",",prefix.Select(t => t.ToJson()));
            await Web.InvokeScript($"freeSlateViewer.navigate({target.ToJson()},[{steps}])");
        }
    }
}
