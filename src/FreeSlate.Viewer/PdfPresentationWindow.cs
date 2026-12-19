using System.Diagnostics;
using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Avalonia.Threading;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    bool startingPresentation;

    internal async Task PresentPdfAsync()
    {
        if (startingPresentation || view is not { } shown || !IsPdf(shown.Path)) return;
        startingPresentation = true;
        try
        {
            int number = int.TryParse(PageBox.Text, out int page) ? Math.Clamp(page,1,Math.Max(1,pageCount)) : 1;
            using var doc = await Task.Run(() =>
            {
                var pdf = OpenPdfForOutput(shown);
                try { shown.Changes?.Apply(pdf); return pdf; }
                catch { pdf.Dispose(); throw; }
            });
            if (view != shown) return;
            using var presentation = doc.StartPresentation(number);
            var slides = new PdfPresentationWindow(doc,presentation);
            await slides.ShowDialog(this);
            if (slides.Failure != null) StatusText.Text = slides.Failure;
        }
        catch (Exception ex) { StatusText.Text = $"Präsentation nicht verfügbar. {ex.Message}"; }
        finally { startingPresentation = false; }
    }
}

sealed class PdfPresentationWindow : Window
{
    readonly PdfDocument doc;
    readonly PdfDocument.Presentation presentation;
    readonly Image image = new() { Stretch = Stretch.Fill };
    readonly DispatcherTimer timer = new() { Interval = TimeSpan.FromMilliseconds(20) };
    readonly Stopwatch clock = new();
    WriteableBitmap? bitmap;
    PdfSlide? previous, current;
    readonly Queue<(PdfSlide Slide,PdfPageTransition? Effect)> queue=new();
    PdfPageTransition? running;
    internal string? CurrentTransition => previous==null ? null : running?.Style;
    internal int PendingImages => queue.Count;
    int[] pixels = [];
    double last;
    int width, height;
    bool stopped, preparing;
    public string? Failure { get; private set; }
    internal int CurrentPage => presentation.Frame.Page;

    public PdfPresentationWindow(PdfDocument document, PdfDocument.Presentation show)
    {
        doc = document;
        presentation = show;
        doc.ActionTransition+=Capture;
        Title = "PDF-Präsentation";
        Background = Brushes.Black;
        WindowState = WindowState.FullScreen;
        ShowInTaskbar = false;
        Content = image;
        Opened += (_,_) => Display(presentation.Frame,false);
        Closed += (_,_) =>
        {
            stopped = true;
            doc.ActionTransition-=Capture;
            queue.Clear();
            previous=current=null;
            timer.Stop();
            image.Source = null;
            bitmap?.Dispose();
            bitmap = null;
        };
        timer.Tick += (_,_) => Tick();
        KeyDown += (_,args) =>
        {
            switch (args.Key)
            {
                case Key.Escape or Key.F11: Close(); break;
                case Key.Left or Key.Up or Key.PageUp or Key.Back: Move(() => presentation.Step(true)); break;
                case Key.Space or Key.Enter or Key.Right or Key.Down or Key.PageDown: Move(() => presentation.Step()); break;
                case Key.Home: Move(() => presentation.GoTo(1)); break;
                case Key.End: Move(() => presentation.GoTo(doc.PageCount)); break;
                default: return;
            }
            args.Handled = true;
        };
        PointerPressed += (_,args) =>
        {
            var button = args.GetCurrentPoint(this).Properties;
            if (button.IsRightButtonPressed) Move(() => presentation.Step(true));
            else if (button.IsLeftButtonPressed) Move(() => Click(args.GetPosition(image)));
            else return;
            args.Handled = true;
        };
    }

    PdfPresentationFrame? Click(Point point)
    {
        int page = CurrentPage;
        var (w,h) = doc.Size(page);
        var bounds = image.Bounds;
        double scale = Math.Min(bounds.Width/w,bounds.Height/h);
        if (!(scale > 0)) return null;
        double x = (point.X - bounds.Width/2)/scale+w/2;
        double y = (point.Y - bounds.Height/2)/scale+h/2;
        if (doc.AnnotationAt(page,x,y) is not { } target) return presentation.Step();
        // Restrict presentation clicks to local destinations and local effects.
        var id = new PdfAnnotationRef(page,target.Index);
        var down = doc.DispatchAnnotationInput(PdfAnnotationInput.Press,id,new(x,y));
        var up = doc.DispatchAnnotationInput(PdfAnnotationInput.Release,id,new(x,y));
        doc.DispatchAnnotationInput(PdfAnnotationInput.Cancel);
        var dest = up.Destination ?? down.Destination;
        return dest == null ? presentation.Frame with { Transition = null } : presentation.GoTo(dest.Page);
    }

    void Fail(Exception ex)
    {
        Failure = $"Präsentation beendet. {ex.Message}";
        Close();
    }

    void Move(Func<PdfPresentationFrame?> action)
    {
        if (preparing || stopped) return;
        try
        {
            // A new manual step skips the unplayed part of the current sequence.
            if (queue.Count>0)
            {
                current=queue.Last().Slide;
                queue.Clear();
                previous=null;
                Paint(0);
            }
            if (action() is { } frame) Display(frame,true);
            else if (previous == null && presentation.Frame.AdvanceAfterSeconds == null) timer.Stop();
        }
        catch (Exception ex) { Fail(ex); }
    }

    // Decode on the UI thread, as with the scene recorder, so that a close
    // releases the reader only after the current page has finished drawing.
    void Display(PdfPresentationFrame frame,bool animate)
    {
        preparing = true;
        try
        {
            timer.Stop();
            double density = RenderScaling;
            double w = Math.Max(1,Bounds.Width*density), h = Math.Max(1,Bounds.Height*density);
            double shrink = Math.Min(1, Math.Sqrt(4_000_000/(w*h)));
            int targetWidth = Math.Max(1,(int)(w*shrink)), targetHeight = Math.Max(1,(int)(h*shrink));
            if (bitmap == null || width != targetWidth || height != targetHeight)
            {
                (width,height) = (targetWidth,targetHeight);
                image.Source = null;
                bitmap?.Dispose();
                bitmap = new(new PixelSize(width,height),new Vector(96,96),PixelFormat.Bgra8888,AlphaFormat.Premul);
                pixels = new int[width*height];
                queue.Clear();
                current = null;
            }
            var (pageWidth,pageHeight) = doc.Size(frame.Page);
            double scale = Math.Min(width/pageWidth,height/pageHeight)*.75/density;
            doc.ConfigureLayers(doc.ActiveLayerConfiguration,zoom:scale);
            var final=animate ? frame.Transition : null;
            // Presentation.Frame also carries the last action transition for
            // single-frame clients. It has already been captured at that action.
            if (queue.Any(item=>ReferenceEquals(item.Effect,final))) final=null;
            queue.Enqueue((new PdfSlide(doc.DisplayPage(frame.Page).Scene,width,height),final));
            NextImage();
            image.Source = bitmap;
        }
        catch (Exception ex) { Fail(ex); }
        finally { preparing = false; }
    }

    void Capture(int page,PdfPageTransition transition)
    {
        if (stopped || bitmap==null || current==null) return;
        // Bound both slide storage and the work of playing a document-defined chain.
        if (queue.Count>=128 || (long)(queue.Count+1)*width*height>32_000_000)
            throw new InvalidDataException("Zu viele Übergänge in einer PDF-Aktionsfolge.");
        queue.Enqueue((new PdfSlide(doc.DisplayPage(page).Scene,width,height),transition));
    }

    void NextImage()
    {
        do
        {
            var (slide,transition)=queue.Dequeue();
            running=transition;
            previous=running is { Style:not "R",DurationSeconds:>0 } ? current : null;
            current=slide;
        }
        while (previous==null && queue.Count>0);
        last=0;
        clock.Restart();
        Paint(0);
        if (previous!=null || presentation.Frame.AdvanceAfterSeconds!=null) timer.Start();
        else timer.Stop();
    }

    void Paint(double fraction)
    {
        if (bitmap == null || current == null) return;
        if (previous == null) current.Pixels.Span.CopyTo(pixels);
        else current.DrawTransition(previous,running!,fraction,pixels);
        using (var buffer = bitmap.Lock())
        {
            if (buffer.RowBytes == width*4) Marshal.Copy(pixels,0,buffer.Address,pixels.Length);
            else for (int i=0;i<height;i++)
                Marshal.Copy(pixels,i*width,buffer.Address+i*buffer.RowBytes,width);
        }
        image.InvalidateVisual();
    }

    void Tick()
    {
        if (preparing || stopped) return;
        double now = clock.Elapsed.TotalSeconds;
        if (previous != null)
        {
            try
            {
                double elapsed = now/running!.DurationSeconds;
                Paint(Math.Min(1,elapsed));
                if (elapsed < 1) return;
                previous = null;
                if (queue.Count>0) { NextImage(); return; }
                if (presentation.Frame.AdvanceAfterSeconds == null) timer.Stop();
                last = now;
            }
            catch (Exception ex) { Fail(ex); }
            return;
        }
        double delta = now-last;
        last = now;
        Move(() => presentation.Elapse(delta));
    }
}
