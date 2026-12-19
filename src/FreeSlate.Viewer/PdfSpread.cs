using System.Text.Json;
using Avalonia.Controls;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    bool settingSpread, pdfReverse;
    int spreadMode;

    void ConfigureSpread(PdfDocument? imported, bool keep)
    {
        settingSpread = true;
        try
        {
            var prefs = imported?.ViewerPreferences;
            pdfReverse = prefs?.Direction == "R2L";
            if (!keep || prefs == null)
                spreadMode = prefs?.PageLayout switch
                {
                    "TwoColumnLeft" or "TwoPageLeft" => 1,
                    "TwoColumnRight" or "TwoPageRight" => 2,
                    _ => 0
                };
            PdfSpreadBox.SelectedIndex = spreadMode;
        }
        finally { settingSpread = false; }
    }

    async Task ApplyBrowserSpread()
    {
        if (scripted && view?.Html != null && IsPdf(view.Path))
            await Web.InvokeScript($"freeSlateViewer.spread({spreadMode},{(pdfReverse ? "true" : "false")})");
    }

    async void OnSpreadChanged(object? sender, SelectionChangedEventArgs args)
    {
        if (settingSpread || view == null || !IsPdf(view.Path) || PdfSpreadBox.SelectedIndex is < 0 or > 2) return;
        spreadMode = PdfSpreadBox.SelectedIndex;
        if (view.Scenes != null) ScenePages.SetSpread(spreadMode,pdfReverse);
        else
        {
            try { await ApplyBrowserSpread(); }
            catch (Exception ex) { StatusText.Text = $"Seitenanordnung konnte nicht geändert werden. {ex.Message}"; }
        }
    }

    async Task<int[]> VisiblePdfPages(int count)
    {
        int[] visible = [];
        if (view?.Scenes != null) visible = ScenePages.VisiblePageNumbers();
        else if (scripted)
        {
            string? reply = await Web.InvokeScript("freeSlateViewer.visiblePages()");
            if (!string.IsNullOrEmpty(reply) && reply.Length <= 1_000_000)
            {
                if (reply.StartsWith('"')) reply = JsonSerializer.Deserialize<string>(reply);
                if (reply != null) visible = JsonSerializer.Deserialize<int[]>(reply) ?? [];
            }
        }
        visible = visible.Where(n => n >= 1 && n <= count).Distinct().ToArray();
        if (visible.Length > 0) return visible;
        return [int.TryParse(PageBox.Text, out int page) && page >= 1 && page <= count ? page : 1];
    }
}
