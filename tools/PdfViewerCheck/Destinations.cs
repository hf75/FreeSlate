using Avalonia;
using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckDestinations(MainWindow app,string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"dest.pdf"));
        await Task.Delay(140);
        var scroll = Find<ScrollViewer>(app,"SkiaScroll");
        var zoom = Find<ComboBox>(app,"ZoomBox");
        var view = app.PageView;

        void At(string name,int page,double z,double x,double y)
        {
            var box = view.DisplayedPage(page);
            var expected = new Vector(-x*z*4/3,-y*z*4/3);
            Check(Math.Abs(view.DisplayZoom-z)<.0001 && Math.Abs(box.X-expected.X)<1.1 &&
                  Math.Abs(box.Y-expected.Y)<1.1,
                  $"{name} p{page} at {box.X:F2},{box.Y:F2} z={view.DisplayZoom:F5}, expected {expected.X:F2},{expected.Y:F2} z={z:F5}");
        }
        async Task Follow(int i)
        {
            var p = view.DisplayedPage(1);
            double scale = view.DisplayZoom*4/3;
            var target = view.LinkAt(new Point(p.X+scroll.Offset.X+60*scale,p.Y+scroll.Offset.Y+(30+i*45)*scale));
            if (target == null) throw new InvalidDataException($"Missing link {i}");
            app.Follow(target);
            await Task.Delay(100);
        }

        double W() => scroll.Viewport.Width*.75;
        double H() => scroll.Viewport.Height*.75;
        void Full(string name,double left,double top,double width,double height)
        {
            double z = Math.Min(W()/width,H()/height);
            At(name,2,z,left+(width-W()/z)/2,top+(height-H()/z)/2);
        }

        At("OpenAction",1,1.5,44,125);
        await Follow(8);
        At("Null coordinates and zero zoom",1,1.5,44,125);
        await Follow(0);
        At("Named end of last page",2,2.25,1140,770);
        Check(zoom.SelectedIndex == -1 && zoom.PlaceholderText?.Contains("225") == true,"Show non-preset zoom");
        await Follow(1);
        Full("Fit",0,0,1200,800);
        await Follow(2);
        At("FitV",2,H()/800,120,0);
        await Follow(3);
        At("FitH",2,W()/1200,0,110);
        await Follow(4);
        Full("FitR",320,180,160,300);
        await Follow(5);
        Full("FitB",200,180,600,400);
        await Follow(6);
        At("FitBV",2,H()/400,120,180);
        await Follow(7);
        At("FitBH",2,W()/600,200,110);
        await Follow(9);
        At("GoTo",1,1.5,44,125);
        await Follow(10);
        At("Retain y at quarter turn",2,1.5,120,125);
        await Follow(11);
        At("Retain x at quarter turn",2,1.5,120,110);
        Find<ComboBox>(app,"PdfSpreadBox").SelectedIndex = 1;
        await Task.Delay(100);
        await Follow(0);
        At("Spread with right margin",2,2.25,1140,770);
        var dialog = await Open(app,"Lesezeichen");
        var outline = dialog.GetVisualDescendants().OfType<ListBox>().First(s => s.IsEffectivelyVisible);
        outline.SelectedIndex = 0;
        Click(dialog.GetVisualDescendants().OfType<Button>().First(b => b.IsEffectivelyVisible && b.Content as string == "Zur Seite"));
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await Task.Delay(100);
        Full("Bookmark",320,180,160,300);
        await app.LoadAsync(Path.Combine(folder,"facing.pdf"));
        await Task.Delay(120);
        Check(zoom.SelectedIndex==5 && Math.Abs(view.DisplayZoom-1)<.0001,"Restore the zoom preset on another document");
    }
}
