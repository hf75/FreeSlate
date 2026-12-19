using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using FreeSlate.Rendering;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckCompatibility(MainWindow app,string folder)
    {
        string path=Path.Combine(folder,"future-partial.pdf");
        byte[] source=File.ReadAllBytes(path);
        await app.LoadAsync(path);
        var status=Find<TextBlock>(app,"StatusText");
        var scenes=app.PageView.Scenes;
        Check(Find<Border>(app,"WindowStatus").IsVisible &&
            status.Text?.Contains("Unbekannte PDF-Version")==true &&
            status.Text.Contains("Seite 2") && !status.Text.Contains("Seite 3"),
            "The first feature error remains visible despite a content-only preference");
        Check(scenes.Select(s=>s.Number).SequenceEqual([1,2,3,4]) &&
            scenes[0].Items.OfType<VectorCanvas>().Any() && scenes[3].Items.OfType<VectorCanvas>().Any(),
            "Display intact pages before and after the unfamiliar feature");
        Check(scenes[1].Items.OfType<LabelItem>().Single().Text=="Keine Vorschau" &&
            scenes[2].Items.OfType<LabelItem>().Single().Text=="Unvollständige Vorschau" &&
            scenes[2].Items.OfType<VectorCanvas>().Any(),
            "Distinguish unavailable and partially rendered pages without repeated prompts");
        bool Locked() => new[]{"PdfButton","SaveButton","PrintButton","PdfOptionsButton"}
            .All(name=>!Find<Button>(app,name).IsEnabled);
        Check(Locked(),"Disable partial exports, printing and editing");
        var toggle=Find<ToggleButton>(app,"BrowserToggle");
        toggle.IsChecked=true;
        await app.ReloadAsync();
        Check(app.PageView.Scenes.Count==4 && Find<ScrollViewer>(app,"SkiaScroll").IsVisible && Locked(),
            "A browser preference still keeps incomplete content in a native preview");
        toggle.IsChecked=false;
        await app.ReloadAsync();
        Check(source.SequenceEqual(File.ReadAllBytes(path)),"Compatibility preview leaves its input unchanged");
        await app.LoadAsync(Path.Combine(folder,"future.pdf"));
        Check(!Locked() && app.PageView.Scenes.Count==1 && status.Text?.Contains("Seite 2")==false,
            "The next readable document starts with a fresh notice session");
    }
}
