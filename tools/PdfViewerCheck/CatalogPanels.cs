using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckCatalogPanels(MainWindow app,string folder)
    {
        var side=Find<Border>(app,"PdfSide");
        var selector=Find<ComboBox>(app,"PdfSideChoice");
        var show=Find<ToggleButton>(app,"PdfSideButton");
        var full=Find<Button>(app,"PdfFullScreenButton");
        string SelectedPage()=>Find<TextBox>(app,"PageBox").Text ?? "";
        T? Visible<T>(string name) where T:Control =>
            side.GetVisualDescendants().OfType<T>().FirstOrDefault(c=>c.IsEffectivelyVisible && c.Name==name);
        async Task OpenMode(string mode)
        {
            string path=Path.Combine(folder,"panel-"+mode+".pdf");
            byte[] before=File.ReadAllBytes(path);
            await app.LoadAsync(path);
            await Task.Delay(150);
            Check(before.SequenceEqual(File.ReadAllBytes(path)) && show.IsVisible,"Open catalog mode "+mode+" from unchanged source");
        }
        await OpenMode("UseNone");
        Check(!side.IsVisible && show.IsChecked==false && !full.IsVisible,"Default document has no initial side panel");
        await OpenMode("UseOutlines");
        var outline=Visible<ListBox>("PdfOutline");
        Check(side.IsVisible && selector.SelectedIndex==1 && outline?.ItemCount==1,"Display initial bookmark panel");
        outline!.SelectedIndex=0;
        Click(Visible<Button>("PdfOutlineJump")!);
        await Wait(()=>SelectedPage()=="2");
        Check(side.IsVisible,"Follow a local bookmark without dismissing the initial panel");
        Click(Find<Button>(app,"PdfSideClose"));
        await app.ReloadAsync();
        Check(!side.IsVisible && !full.IsVisible,"Retain a dismissed panel when reloading the same source");

        await OpenMode("UseThumbs");
        var previews=Visible<ListBox>("PdfSidePreviews");
        Check(previews?.ItemCount==2 && selector.SelectedIndex==0 && app.Title?.StartsWith("Catalog title")==true,
            "Use page previews and a declared document title");
        await Wait(()=>previews!.GetVisualDescendants().OfType<Image>().Any(image=>image.Source!=null));
        Check(previews!.GetVisualDescendants().OfType<TextBlock>().Any(label=>label.Text=="Part 1  ·  1"),
            "Render visible page previews with page labels");
        var natural=Find<Button>(app,"PdfOriginalZoom");
        Check(!natural.IsVisible,"No captured scale on an ordinary first page");
        previews!.SelectedIndex=1;
        await Wait(()=>SelectedPage()=="2" && natural.IsVisible);
        Click(natural);
        var zoom=Find<ComboBox>(app,"ZoomBox");
        await Wait(()=>zoom.PlaceholderText==$"{137.5:0.##} %");
        Check(SelectedPage()=="2","Use the captured magnification on the requested page");
        selector.SelectedIndex=1;
        await Wait(()=>Visible<ListBox>("PdfOutline")!=null);
        await app.ReloadAsync();
        Check(selector.SelectedIndex==1 && side.IsVisible,"Keep the user's selected panel on reload");

        await OpenMode("UseOC");
        Check(!natural.IsVisible,"Clear page-local captured magnification on a file change");
        Check(selector.SelectedIndex==2 && !app.Title!.Contains("Catalog title"),"Open the optional content panel and restore the file title");
        CheckBox? Layer()=>Visible<ListBox>("PdfSideLayers")?.GetVisualDescendants().OfType<CheckBox>().FirstOrDefault();
        await Wait(()=>Layer()!=null);
        var original=Layer()!;
        Check(original.IsChecked==true && original.IsEnabled,"Show the active layer and its lock state");
        original.IsChecked=false;
        Click(original);
        await Wait(()=>Layer() is { IsChecked:false,IsEnabled:true });
        await app.ReloadAsync();
        await Wait(()=>Layer()!=null);
        Check(Layer()!.IsChecked==false,"Retain a sidebar layer change on reload");

        await OpenMode("UseAttachments");
        await Wait(()=>Visible<ListBox>("PdfSideAttachments")!=null);
        var files=Visible<ListBox>("PdfSideAttachments")!;
        var save=Visible<Button>("PdfSideSave")!;
        Check(files.ItemCount==1 && selector.SelectedIndex==3 && !save.IsEnabled,"List embedded files without opening or saving one");
        files.SelectedIndex=0;
        Check(save.IsEnabled,"Enable explicit saving only after selecting an attachment");

        await OpenMode("FileAttachment");
        await app.PdfInputAsync(FreeSlate.PdfAnnotationInput.Activate,new FreeSlate.PdfAnnotationRef(1,1));
        await Wait(()=>Visible<TextBlock>("PdfSideAnnotationDescription")?.Text=="Second drawing");
        Check(selector.SelectedIndex==3 && Visible<ListBox>("PdfSideAttachments") is { ItemCount:1, SelectedIndex:0 }
            && Visible<Button>("PdfSideSave")?.IsEnabled==true,"Offer the activated local file with this annotation's description");
        Click(Visible<Button>("PdfSideAllAttachments")!);
        await Wait(()=>Visible<TextBlock>("PdfSideAnnotationDescription")==null && Visible<ListBox>("PdfSideAttachments")!=null);
        Check(Visible<Button>("PdfSideSave")?.IsEnabled==false,"Clear the annotation selection on return to the complete file list");
        var firstAttachment=new FreeSlate.PdfAnnotationRef(1,0);
        await app.PdfInputAsync(FreeSlate.PdfAnnotationInput.Press,firstAttachment);
        await app.PdfInputAsync(FreeSlate.PdfAnnotationInput.Release,firstAttachment);
        await Wait(()=>Visible<TextBlock>("PdfSideAnnotationDescription")?.Text=="First drawing");
        Check(Visible<ListBox>("PdfSideAttachments")?.SelectedIndex==0,"Select the same stream from another icon without reusing its label");

        await OpenMode("DirectMedia");
        await app.PdfInputAsync(FreeSlate.PdfAnnotationInput.Activate,new FreeSlate.PdfAnnotationRef(1,2));
        Check(!app.OwnedWindows.Any(),"A disabled movie activation never opens a player");
        foreach (var (index,title) in new[] { (1,"Greeting"), (3,"Clip") })
        {
            var pending=app.PdfInputAsync(FreeSlate.PdfAnnotationInput.Activate,new FreeSlate.PdfAnnotationRef(1,index));
            await Wait(()=>app.OwnedWindows.Any() || pending.IsCompleted);
            var prompt=app.OwnedWindows.Single(w=>w.Name=="PdfMediaPrompt");
            T ControlInPrompt<T>(string name) where T:Control =>
                prompt.GetVisualDescendants().OfType<T>().Single(control=>control.Name==name);
            Check(ControlInPrompt<TextBlock>("PdfMediaItem").Text?.Contains(title)==true &&
                ControlInPrompt<Button>("PdfPlayLocal").IsEffectivelyEnabled,"Offer the selected local item before decoding "+title);
            Click(ControlInPrompt<Button>("PdfSkipLocal"));
            await pending;
            Check(!app.OwnedWindows.Any(),"Cancel "+title+" without decoding or starting a player");
        }

        await OpenMode("FullScreen");
        Check(full.IsVisible && selector.SelectedIndex==1 && side.IsVisible && app.WindowState!=WindowState.FullScreen,
            "Offer a presentation and use the non-full-screen outline until the user starts it");
        await OpenMode("UseNone");
        Check(!side.IsVisible && !full.IsVisible && SelectedPage()=="1","Clear prior panel and presentation state on a new document");
    }
}
