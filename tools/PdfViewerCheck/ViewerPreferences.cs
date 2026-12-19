using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckViewerPreferences(MainWindow app,string folder)
    {
        static T Item<T>(Window window,string name) where T:Control =>
            window.GetVisualDescendants().OfType<T>().Single(x=>x.Name==name);
        string path=Path.Combine(folder,"preferences.pdf");
        byte[] before=File.ReadAllBytes(path);
        var toolbar=Find<Border>(app,"Toolbar");
        var status=Find<Border>(app,"WindowStatus");
        var scroll=Find<ScrollViewer>(app,"SkiaScroll");
        await app.LoadAsync(path);
        await Task.Delay(140);
        Check(!toolbar.IsVisible && !status.IsVisible && app.Title?.Contains("Esc")==true,
              "Content-only document retains a keyboard exit hint");
        Check(scroll.VerticalScrollBarVisibility==ScrollBarVisibility.Hidden &&
              scroll.HorizontalScrollBarVisibility==ScrollBarVisibility.Hidden,
              "Suppress scroll bars while preserving a scrollable window");
        Check(app.PageView.Scenes[0].Width==120 && app.PageView.Scenes[0].Height==90,
              "Use MediaBox for display when the document requests a wider frame");
        if (app.Screens.All.Count!=0)
            Check(app.Width==app.MinWidth && app.Height==app.MinHeight,
                  "Fit the first displayed sheet without shrinking past the viewer minimum");
        scroll.Focus();
        app.KeyPressQwerty(PhysicalKey.Escape,RawInputModifiers.None);
        app.KeyReleaseQwerty(PhysicalKey.Escape,RawInputModifiers.None);
        await Wait(()=>toolbar.IsVisible && status.IsVisible);
        Check(scroll.VerticalScrollBarVisibility==ScrollBarVisibility.Auto &&
              scroll.HorizontalScrollBarVisibility==ScrollBarVisibility.Auto,
              "Escape restores the viewer controls");
        await app.ReloadAsync();
        Check(toolbar.IsVisible && status.IsVisible,"A same-source reload retains explicitly revealed controls");
        Click(Find<Button>(app,"PrintButton"));
        await Wait(()=>app.OwnedWindows.Count==1);
        var print=app.OwnedWindows.Single();
        var scale=Item<ComboBox>(print,"PdfPrintScale");
        Check(scale.SelectedIndex==1 && !scale.IsEnabled,"Enforced original size cannot be changed in the dialog");
        Check(Item<ComboBox>(print,"PdfPrintSides").SelectedIndex==2 && Item<CheckBox>(print,"PdfPrintTray").IsChecked==true,
              "Apply long-edge duplex and tray selection from the PDF");
        var ranges=Item<TextBox>(print,"PdfPrintRanges");
        Check(ranges.Text=="1, 2" && Item<NumericUpDown>(print,"PdfPrintCopies").Value==3,
              "Populate one-based ranges and the copy count");
        ranges.Text="1-3";
        Click(Item<Button>(print,"PdfPrintPrepare"));
        Check(print.IsVisible && Item<TextBlock>(print,"PdfPrintIssue").IsVisible,
              "Block a range that extends beyond the source");
        Click(Item<Button>(print,"PdfPrintCancel"));
        await Wait(()=>app.OwnedWindows.Count==0);
        Check(before.SequenceEqual(File.ReadAllBytes(path)),"Cancelling print preparation leaves the file unchanged");

        var dialog=MainWindow.PrintSettingsWindow(new(),false,5);
        var selected=dialog.ShowDialog<PdfPrintSettings?>(app);
        var scaling=Item<ComboBox>(dialog,"PdfPrintScale");
        Check(scaling.IsEnabled && scaling.SelectedIndex==0,"Allow print scaling selection when no lock is active");
        scaling.SelectedIndex=1;
        Item<TextBox>(dialog,"PdfPrintRanges").Text="2-3, 5";
        Click(Item<Button>(dialog,"PdfPrintPrepare"));
        var result=await selected;
        Check(result is { PrintScaling:"None",PrintPageRange:[{ First:2, Last:3 },{ First:5, Last:5 }] },
              "Return edited print settings without dispatching a print job");
        await app.LoadAsync(Path.Combine(folder,"toolbar.pdf"));
        Check(!toolbar.IsVisible && status.IsVisible,"A toolbar-only request leaves page controls accessible");
        await app.LoadAsync(Path.Combine(folder,"panel-UseNone.pdf"));
        Check(toolbar.IsVisible && status.IsVisible,"A new file restores the ordinary application controls");
    }
}
