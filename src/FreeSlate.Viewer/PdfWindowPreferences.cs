using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // Escape and F8 remain available even if a document requests a
    // content-only window. The application has no separate menu bar.
    bool controlsRevealed;
    WindowFrame? originalWindow, preferredWindow;
    readonly record struct WindowFrame(PixelPoint Position,double Width,double Height);

    void ResetPdfWindow()
    {
        Toolbar.IsVisible=WindowStatus.IsVisible=true;
        SkiaScroll.HorizontalScrollBarVisibility=SkiaScroll.VerticalScrollBarVisibility=ScrollBarVisibility.Auto;
        if (originalWindow is { } saved && preferredWindow is { } applied && WindowState==WindowState.Normal)
        {
            // Preserve a manual resize or move performed after opening.
            if (Math.Abs(Width-applied.Width)<1 && Math.Abs(Height-applied.Height)<1)
            {
                Width=saved.Width;
                Height=saved.Height;
            }
            if (Position==applied.Position) Position=saved.Position;
        }
        originalWindow=preferredWindow=null;
    }

    bool RevealPdfWindow()
    {
        if (Toolbar.IsVisible && WindowStatus.IsVisible) return false;
        controlsRevealed=true;
        Toolbar.IsVisible=WindowStatus.IsVisible=true;
        SkiaScroll.HorizontalScrollBarVisibility=SkiaScroll.VerticalScrollBarVisibility=ScrollBarVisibility.Auto;
        ApplyPdfPanel();
        if (view!=null) ShowChanged();
        return true;
    }

    string PdfWindowHint => Toolbar.IsVisible ? "" : "  ·  Esc zeigt die Leisten";

    void ConfigurePdfWindow(PdfInputSession owner)
    {
        if (owner.First) controlsRevealed=false;
        var prefs=owner.Preferences;
        bool contentOnly=!controlsRevealed && prefs.HideWindowUI;
        Toolbar.IsVisible=!contentOnly && (controlsRevealed || !prefs.HideToolbar);
        WindowStatus.IsVisible=!contentOnly;
        if (contentOnly)
            SkiaScroll.HorizontalScrollBarVisibility=SkiaScroll.VerticalScrollBarVisibility=ScrollBarVisibility.Hidden;

        if ((!prefs.CenterWindow && !prefs.FitWindow) || WindowState!=WindowState.Normal ||
            owner.Doc.PageCount<1 || !double.IsFinite(Width+Height)) return;
        var screens=Screens.All;
        if (screens.Count==0) return;
        var screen=screens.MaxBy(s=>
        {
            var r=s.WorkingArea;
            return Math.Max(0,Math.Min(r.Right,Position.X+Width*s.Scaling)-Math.Max(r.X,Position.X))*
                   Math.Max(0,Math.Min(r.Bottom,Position.Y+Height*s.Scaling)-Math.Max(r.Y,Position.Y));
        })!;
        double scale=screen.Scaling;
        var area=screen.WorkingArea;
        if (scale<=0 || area.Width<=0 || area.Height<=0) return;
        originalWindow=new(Position,Width,Height);
        if (prefs.FitWindow)
        {
            int number=owner.Fragment?.Destinations.LastOrDefault()?.Page ?? owner.Opening?.Destination?.Page ?? 1;
            var (width,height)=owner.Doc.Size(Math.Clamp(number,1,owner.Doc.PageCount));
            // Fit a sheet at the viewer's 96 dpi baseline, constrained by
            // the active monitor and the application's minimum dimensions.
            double bar=Toolbar.IsVisible ? Math.Max(52,Toolbar.Bounds.Height) : 0;
            double status=WindowStatus.IsVisible ? Math.Max(32,WindowStatus.Bounds.Height) : 0;
            double panel=panelOpen && !contentOnly ? PdfSide.Width : 0;
            Width=Math.Max(MinWidth,Math.Min(area.Width/scale-16,Math.Ceiling(width*4/3+panel+48)));
            Height=Math.Max(MinHeight,Math.Min(area.Height/scale-44,Math.Ceiling(height*4/3+bar+status+48)));
        }
        double x=prefs.CenterWindow ? area.X+(area.Width-Width*scale)/2 : Position.X;
        double y=prefs.CenterWindow ? area.Y+(area.Height-Height*scale)/2 : Position.Y;
        Position=new PixelPoint(
            (int)Math.Round(Math.Clamp(x,area.X,Math.Max(area.X,area.Right-Width*scale))),
            (int)Math.Round(Math.Clamp(y,area.Y,Math.Max(area.Y,area.Bottom-Height*scale))));
        preferredWindow=new(Position,Width,Height);
    }
}
