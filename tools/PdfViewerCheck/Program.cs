using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static void Check(bool success, string name)
    {
        if (!success) throw new InvalidDataException(name);
        Console.WriteLine("OK " + name);
    }

    static async Task Wait(Func<bool> ready)
    {
        for (int i = 0; i < 500; i++)
        {
            if (ready()) return;
            await Task.Delay(20);
        }
        throw new TimeoutException("Timed out waiting for the PDF viewer.");
    }

    static void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
    static T Find<T>(MainWindow app, string name) where T : Control =>
        app.FindControl<T>(name) ?? throw new InvalidOperationException(name);

    static async Task<Window> Open(MainWindow app, string label)
    {
        var tools = Find<Button>(app, "PdfOptionsButton");
        Click(tools);
        await Wait(() => app.OwnedWindows.Count > 0 || tools.IsEnabled);
        if (app.OwnedWindows.Count == 0) throw new Exception(Find<TextBlock>(app,"StatusText").Text);
        var win = app.OwnedWindows.Single();
        await Task.Delay(60);
        var tabs = win.GetVisualDescendants().OfType<TabControl>().Single();
        tabs.SelectedItem = tabs.Items.Cast<TabItem>().First(t => t.Header?.ToString() == label);
        await Task.Delay(60);
        return win;
    }

    static async Task CheckPanel(MainWindow app, string labels)
    {
        await Task.Delay(120);
        var dialog = await Open(app,"Ebenen");
        var names = string.Concat(dialog.GetVisualDescendants().OfType<CheckBox>().Select(x => x.Content as string));
        var scroll = Find<ScrollViewer>(app,"SkiaScroll");
        Check(labels == names, $"Layer panel {names}, expected {labels} at {scroll.Offset} in {scroll.Viewport}");
        dialog.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
    }

    static async Task CheckSpreads(MainWindow app, string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"facing.pdf"));
        var options = Find<ComboBox>(app,"PdfSpreadBox");
        var zoom = Find<ComboBox>(app,"ZoomBox");
        var scroll = Find<ScrollViewer>(app,"SkiaScroll");
        Check(options.IsVisible && options.SelectedIndex == 1, "Use left-hand odd pages from the catalog");
        zoom.SelectedIndex = 5; // exact CSS 100%
        await CheckPanel(app,"AB");
        scroll.Offset = new Vector(0,600);
        await CheckPanel(app,"ABCD");
        scroll.Offset = new Vector(0,900);
        await CheckPanel(app,"CD");
        scroll.Offset = default;
        options.SelectedIndex = 0;
        await CheckPanel(app,"A");
        scroll.Offset = new Vector(0,600);
        await CheckPanel(app,"AB");
        scroll.Offset = default;
        options.SelectedIndex = 2;
        await CheckPanel(app,"A");
        scroll.Offset = new Vector(0,900);
        await CheckPanel(app,"BC");
        zoom.SelectedIndex = 8; // horizontal scroll at 200%
        await Task.Delay(120);
        scroll.Offset = new Vector(0,1800);
        await CheckPanel(app,"BC");
        app.Width = 800;
        await Task.Delay(100);
        scroll.Offset = new Vector(0,1800);
        await CheckPanel(app,"B");
        scroll.Offset = new Vector(5000,1800);
        await CheckPanel(app,"C");
        app.Width = 1220;
        zoom.SelectedIndex = 5;
        await app.LoadAsync(Path.Combine(folder,"rtl.pdf"));
        Check(options.SelectedIndex == 2, "Use right-hand odd pages from the next catalog");
        await CheckPanel(app,"AB");
    }

    [STAThread]
    static void Main(string[] args)
    {
        if (args.Length != 1) throw new ArgumentException("Expected a PDF fixture directory.");
        AppBuilder.Configure<App>().UseHeadless(new AvaloniaHeadlessPlatformOptions()).SetupWithoutStarting();
        using var stop = new CancellationTokenSource(90_000);
        Environment.ExitCode = 1;
        Dispatcher.UIThread.Post(async () =>
        {
            try
            {
                var app = new MainWindow { Width = 1220, Height = 680 };
                Find<ToggleButton>(app,"BrowserToggle").IsChecked = false;
                Find<ComboBox>(app,"CompareBox").SelectedIndex = 0;
                app.Show();
                await CheckSpreads(app, Path.GetFullPath(args[0]));
                await CheckDestinations(app, Path.GetFullPath(args[0]));
                await CheckFragments(app, Path.GetFullPath(args[0]));
                await CheckInteractive(app, Path.GetFullPath(args[0]));
                await CheckStaticCopies(app, Path.GetFullPath(args[0]));
                await CheckProtectedCopies(app, Path.GetFullPath(args[0]));
                await CheckRedactionCopies(app, Path.GetFullPath(args[0]));
                await CheckRevisionCopies(app, Path.GetFullPath(args[0]));
                await CheckFormCopies(app, Path.GetFullPath(args[0]));
                await CheckPrintFields(app, Path.GetFullPath(args[0]));
                await CheckObjectData(app, Path.GetFullPath(args[0]));
                await CheckBoundaries(app, Path.GetFullPath(args[0]));
                await CheckOutline(app, Path.GetFullPath(args[0]));
                await CheckCatalogPanels(app, Path.GetFullPath(args[0]));
                await CheckViewerPreferences(app, Path.GetFullPath(args[0]));
                await CheckPades(app, Path.GetFullPath(args[0]));
                await CheckFormFiles(app, Path.GetFullPath(args[0]));
                await CheckMedia(app, Path.GetFullPath(args[0]));
                await CheckPortfolio(app, Path.GetFullPath(args[0]));
                await CheckCompatibility(app, Path.GetFullPath(args[0]));
                await app.LoadAsync(Path.Combine(args[0],"future.pdf"));
                var status = Find<TextBlock>(app,"StatusText");
                Check(status.Text?.Contains("Unbekannte PDF-Version") == true &&
                    Find<TextBlock>(app,"PageCount").Text == "von 1", "Open a future version with a visible compatibility warning");
                await app.LoadAsync(Path.Combine(args[0],"requested.pdf"));
                Check(status.Text?.Contains("Anforderungen") == true, "Warn for unmet PDF processor requirements");
                await app.LoadAsync(Path.Combine(args[0],"facing.pdf"));
                Check(status.Text?.Contains("Anforderungen") == false &&
                    !status.Text.Contains("Unbekannte PDF-Version"), "Clear PDF version and requirement warnings on next file");
                Environment.ExitCode = 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); }
            finally { stop.Cancel(); }
        });
        Dispatcher.UIThread.MainLoop(stop.Token);
    }
}
