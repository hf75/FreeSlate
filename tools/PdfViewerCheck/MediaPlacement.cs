using Avalonia;
using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckMediaConsent(Window owner)
    {
        var request=new PdfMediaWindow { Kind=0,TitleBar=false,UserClose=false,Title="untrusted" };
        Check(MainWindow.PlaybackTitle(request)=="PDF · Lokale Wiedergabe","Untitled media keeps its player identity");
        string title=MainWindow.PlaybackTitle(request with { TitleBar=true,Title="Film\n\u202e A" });
        Check(title=="PDF · Lokale Wiedergabe · \u2068Film A\u2069","Untrusted media title cannot inject control characters");
        foreach (int kind in new[] { 0,1 })
        {
            var pending=MainWindow.AuthorizePlaybackWindow(owner,request with { Kind=kind },default);
            await Wait(()=>owner.OwnedWindows.Count==1);
            var prompt=owner.OwnedWindows.Single();
            Check(prompt.Name=="PdfMediaWindowPermission" && !pending.IsCompleted,
                kind==0 ? "Floating media needs a user decision" : "Full-screen media needs a user decision");
            string button=kind==0?"PdfCancelMediaWindow":"PdfGrantMediaWindow";
            Click(prompt.GetVisualDescendants().OfType<Button>().Single(b=>b.Name==button));
            Check(await pending==(kind==1),kind==0 ? "Reject a separate player" : "Allow full-screen playback");
            await Wait(()=>owner.OwnedWindows.Count==0);
        }
        Check(!await MainWindow.AuthorizePlaybackWindow(owner,request with { Kind=2 },default),
            "The local player does not run hidden");
        Check(await MainWindow.AuthorizePlaybackWindow(owner,request with { Kind=3 },default),
            "An ordinary media view needs no separate window grant");
    }

    static void CheckModelPlacement(Window owner)
    {
        var target=new Window { Width=500,Height=420 };
        try
        {
            var frame=new PdfRichWindow(new(288,72,576),new(216,72,432),"Far","Near",18,18,false);
            var view=new PdfRichPresentation("Embedded",false,false,true,false,frame);
            MainWindow.PositionRich(owner,target,view);
            Check(target.Width==500 && target.Height==420,"Embedded artwork ignores floating geometry");
            MainWindow.PositionRich(owner,target,view with { Style="Windowed" });
            double w=owner.ClientSize.Width,h=owner.ClientSize.Height;
            var at=owner.PointToScreen(new Point(0,0));
            double scale=owner.RenderScaling;
            var x=at.X+Math.Round(Math.Max(0,w-384-24)*scale);
            var y=at.Y+Math.Round(Math.Clamp(h-288,0,24)*scale);
            Check(Math.Abs(target.Width-Math.Min(w,384))<.01 && Math.Abs(target.Height-Math.Min(h,288))<.01 &&
                Math.Abs(target.Position.X-x)<=1 && Math.Abs(target.Position.Y-y)<=1,
                "RichMedia and 3D windows use points and the document area");
            Check(target.MinWidth==Math.Min(w,96) && target.MaxWidth==Math.Min(w,768) &&
                target.MinHeight==Math.Min(h,96) && target.MaxHeight==Math.Min(h,576),
                "RichMedia and 3D resize limits");
        }
        finally { target.Close(); }
    }
}
