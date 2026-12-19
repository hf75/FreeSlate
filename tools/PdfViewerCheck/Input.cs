using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.VisualTree;
using FreeSlate.Rendering;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckInteractive(MainWindow app, string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"interactive.pdf"));
        await Task.Delay(150);
        var page = app.PageView;
        var scroll = Find<ScrollViewer>(app,"SkiaScroll");
        string Html() => HtmlScene.Page(page.DrawnPage(0));
        Point Local(double x,double y)
        {
            var box = page.DisplayedPage(1);
            return new Point(box.X+scroll.Offset.X+x*page.DisplayZoom*4/3,
                box.Y+scroll.Offset.Y+y*page.DisplayZoom*4/3);
        }
        Point WindowPoint(double x,double y) => page.TranslatePoint(Local(x,y),app)!.Value;
        void Tap(double x,double y)
        {
            var p = WindowPoint(x,y);
            app.MouseMove(p);
            app.MouseDown(p,MouseButton.Left);
            app.MouseUp(p,MouseButton.Left);
        }
        Check(page.AnnotationAt(Local(70,55))?.Index == 0 && page.LinkAt(Local(23,23)) == null &&
            page.AnnotationAt(Local(23,23)) == null, "Hit the diamond, leave corners inactive");
        Check(Html().Contains("#FF0000"), "Normal appearance");
        var middle = WindowPoint(70,55);
        app.MouseMove(middle);
        await Wait(() => Html().Contains("#00FF00"));
        Check(!Html().Contains("#FF0000"),"Real pointer enters the annotation");
        app.MouseDown(middle,MouseButton.Left);
        await Wait(() => Html().Contains("#0000FF"));
        Check(!Html().Contains("#00FF00"),"Down replaces rollover");
        app.MouseMove(WindowPoint(135,99),RawInputModifiers.LeftMouseButton);
        app.MouseUp(WindowPoint(135,99),MouseButton.Left);
        await Wait(() => Html().Contains("#FF0000"));
        Check(page.DisplayZoom != 2, "Releasing outside cancels navigation");
        Tap(63,147);
        await Wait(() => Html().Contains("#00FFFF"));
        Check(!Html().Contains("#FFFF00"),"Checkbox state from physical click");
        Tap(218,29);
        await Wait(() => Html().Contains("aria-label=\"N\""));
        Check(Html().Contains("aria-label=\"o\""),"Show parent text in a popup");
        Tap(218,29);
        await Wait(() => !Html().Contains("aria-label=\"N\""));
        Check(page.AnnotationKey(Key.Escape,KeyModifiers.None) && page.AnnotationKey(Key.Tab,KeyModifiers.None),
            "Start keyboard traversal");
        await Wait(() => Html().Contains("#146EE6"));
        app.KeyPressQwerty(PhysicalKey.Space,RawInputModifiers.None);
        app.KeyReleaseQwerty(PhysicalKey.Space,RawInputModifiers.None);
        await Wait(() => Html().Contains("#FFFF00"));
        Check(!Html().Contains("#00FFFF"),"W visits widgets first and Space toggles a checkbox");
        Tap(230,150);
        await Wait(() => app.OwnedWindows.Count > 0);
        var form = app.OwnedWindows.Single();
        await Task.Delay(100);
        var field = form.GetVisualDescendants().OfType<TextBox>().SingleOrDefault(x => x.Name == "PdfFieldValue");
        Check(field?.Text == "B","Direct field click opens the selected field");
        form.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Tap(70,55);
        await Wait(() => Math.Abs(page.DisplayZoom-2)<.0001);
        await Wait(() => page.AnnotationAt(Local(249,53)) == null);
        Check(page.AnnotationAt(Local(215,26))?.Index == 1, "Destination zoom preserves fixed note dimensions");
        await app.LoadAsync(Path.Combine(folder,"facing.pdf"));
        Check(page.AnnotationAt(Local(70,55)) == null, "Replacing the document drops active targets");
        await app.LoadAsync(Path.Combine(folder,"show.pdf"));
        await Task.Delay(150);
        Find<TextBox>(app,"PageBox").Text = "1";
        var presenting = app.PresentPdfAsync();
        await Wait(() => app.OwnedWindows.Count > 0 || presenting.IsCompleted);
        if (presenting.IsCompleted) throw new InvalidDataException(Find<TextBlock>(app,"StatusText").Text);
        var slide = (PdfPresentationWindow)app.OwnedWindows.Single();
        await Task.Delay(100);
        Check(slide.CurrentPage == 1 && slide.Failure == null,$"Open the primary presentation node p{slide.CurrentPage} {slide.Failure}");
        void Keypress(PhysicalKey key)
        {
            slide.KeyPressQwerty(key,RawInputModifiers.None);
            slide.KeyReleaseQwerty(key,RawInputModifiers.None);
        }
        Keypress(PhysicalKey.ArrowRight);
        await Task.Delay(90);
        Check(slide.CurrentPage == 1,"First arrow advances the node");
        Check(slide.CurrentTransition=="Dissolve" && slide.PendingImages==2,
            "The presentation holds both transition steps and the final layer state");
        Keypress(PhysicalKey.ArrowRight);
        await Task.Delay(90);
        Check(slide.CurrentPage == 2,"Second arrow advances the page");
        Keypress(PhysicalKey.ArrowLeft);
        await Task.Delay(90);
        Check(slide.CurrentPage == 1,"Back enters the previous page");
        slide.KeyPressQwerty(PhysicalKey.Escape,RawInputModifiers.None);
        await presenting;
        Check(app.OwnedWindows.Count == 0,"Exit the full-screen presentation");
        var actions = new List<string>();
        app.ViewEventsApplied += s => actions.AddRange(s.Events.Select(e => e.Trigger));
        await app.LoadAsync(Path.Combine(folder,"events.pdf"));
        await Wait(() => !Html().Contains("#FF0000"));
        Check(!Html().Contains("#00FF00") && actions.SequenceEqual(["PO"]),"Catalog action before annotation page-open");
        page.GoTo(2);
        await Wait(() => Html().Contains("#FF0000"));
        Check(!Html().Contains("#00FF00") && actions.SequenceEqual(["PO","O"]),"Moving to page two shows the first target only");
        page.GoTo(1);
        await Wait(() => !Html().Contains("#FF0000"));
        Check(!Html().Contains("#00FF00") && actions.SequenceEqual(["PO","O","PO"]),"A hidden annotation receives page-open on return");
    }
}
