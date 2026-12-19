using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckBoundaries(MainWindow app,string folder)
    {
        string path=Path.Combine(folder,"boundaries.pdf");
        var before=File.ReadAllBytes(path);
        await app.LoadAsync(path);
        var dialog=await Open(app,"Dokument");
        Click(dialog.GetVisualDescendants().OfType<Button>().Single(b=>b.Name=="PdfBoundaries"));
        await Wait(()=>dialog.OwnedWindows.Count==1);
        var frame=dialog.OwnedWindows.Single();
        await Wait(()=>frame.GetVisualDescendants().OfType<Image>().Any(c=>c.Name=="PdfBoundaryImage" && c.Source!=null));
        T Control<T>(string name) where T:Avalonia.Controls.Control =>
            frame.GetVisualDescendants().OfType<T>().Single(x=>x.Name==name);
        var message=Control<TextBlock>("PdfBoundarySummary");
        var image=Control<Image>("PdfBoundaryImage");
        var trim=Control<CheckBox>("PdfGuideTrimBox");
        Check(message.Text?.Contains("Endformat 100 × 70 pt")==true && trim.IsEnabled,
            "Report the actual trim dimensions of the displayed page");
        Check(!Control<CheckBox>("PdfGuideArtBox").IsEnabled,"No guideline for a missing art box");
        trim.IsChecked=false;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Papierformat")==true);
        Check(trim.IsChecked==false && message.Text?.Contains("Endformat")==false,
            "Toggle a guide without changing page data");
        Control<NumericUpDown>("PdfBoundaryPage").Value=2;
        await Wait(()=>image.Source!=null && !trim.IsEnabled);
        Check(message.Text?.Contains("Papierformat 120 × 90 pt")==true,
            "The preview refreshes the available boxes after a page change");
        Control<ComboBox>("PdfBoundaryMode").SelectedIndex=1;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Deep Blue")==true);
        Check(message.Text?.Contains("Cyan")==true && !trim.IsEffectivelyVisible,
            "Show the complete stored separation group without screen guides");
        Check(message.Text?.Contains("Deep Blue Küste")==true,"Display decoded UTF-8 spot names without changing the plate identifier");
        var policy=Control<ComboBox>("PdfHalftoneSelection");
        var dots=Control<CheckBox>("PdfHalftoneDots");
        var levels=Control<NumericUpDown>("PdfHalftoneLevels");
        var scan=Control<CheckBox>("PdfDevicePixels");
        Check(!levels.IsEnabled && levels.Value==2 && scan.IsEffectivelyVisible && scan.IsChecked!=true,
            "Continuous tone has no level selection or hard pixel edges");
        Check(policy.IsEffectivelyVisible && policy.SelectedIndex==0 && dots.IsChecked!=true &&
            message.Text?.Contains("Tonwerte, klassisch")==true,"Default to classic continuous-tone plates");
        policy.SelectedIndex=1;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Tonwerte, objektbezogen")==true);
        Check(message.Text?.Contains("Deep Blue")==true,"Keep the named separation after changing the screen policy");
        dots.IsChecked=true;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Rasterpunkte, objektbezogen")==true);
        Check(message.Text?.Contains("Cyan")==true,"Show the screened plates with the selected policy");
        Check(levels.IsEnabled && levels.Minimum==2 && levels.Maximum==256,"Offer 2 to 256 steps per plate");
        levels.Value=4;
        await Wait(()=>image.Source!=null && message.Text?.Contains("4 Stufen je Farbe, objektbezogen")==true);
        Check(message.Text?.Contains("Deep Blue Küste")==true,"Multilevel screening preserves named plates");
        scan.IsChecked=true;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Ganze Pixel")==true);
        Check(message.Text?.Contains("4 Stufen je Farbe")==true,"Scan conversion and screen depth are independent");
        dots.IsChecked=false;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Tonwerte, objektbezogen")==true);
        Check(!levels.IsEnabled && levels.Value==4 && message.Text?.Contains("Ganze Pixel")==true,
            "Switch off screening without losing its selected depth or changing pixel sampling");
        Control<ComboBox>("PdfBoundaryMode").SelectedIndex=0;
        await Wait(()=>image.Source!=null && message.Text?.Contains("Papierformat")==true);
        Check(!dots.IsEffectivelyVisible && !policy.IsEffectivelyVisible && !levels.IsEffectivelyVisible && !scan.IsEffectivelyVisible,"Keep screen choices in the print preview");
        Click(Control<Button>("PdfBoundaryClose"));
        await Wait(()=>dialog.OwnedWindows.Count==0);
        dialog.Close();
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(before.SequenceEqual(File.ReadAllBytes(path)),"Proof windows leave the PDF unchanged");
    }
}
