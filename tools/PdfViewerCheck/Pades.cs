using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckPades(MainWindow app,string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"pades.pdf"));
        var dialog = await Open(app,"Dokument");
        var button = dialog.GetVisualDescendants().OfType<Button>().Single(x=>x.Name=="PdfVerifySignatures");
        var summary = dialog.GetVisualDescendants().OfType<SelectableTextBlock>().Single(x=>x.Name=="PdfSignatureSummary");
        Click(button);
        await Wait(()=>button.IsEnabled && !string.IsNullOrEmpty(summary.Text));
        string text = summary.Text!;
        Check(text.Contains("erfasste Bytes stimmen überein") &&
            text.Contains("PAdES-E-EPES · Profilvorgaben verletzt"),"Distinguish matching bytes from conflicting PAdES claims");
        Check(text.Contains("Signaturrichtlinie 1.2.3.4 · in dieser Ansicht ungeprüft"),
            "Leave acceptance of an explicit policy to the offline verifier");
        Check(text.Contains("zum signierten Inhalt. Die Zeit ist unbestätigt."),
            "Distinguish an untrusted content timestamp from a signature timestamp");
        dialog.Close();
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
    }
}
