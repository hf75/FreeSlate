using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;

namespace FreeSlate.Viewer;

public partial class App : Application
{
    public override void Initialize() => AvaloniaXamlLoader.Load(this);

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var window = new MainWindow();
            if (desktop.Args is [var path, ..])
                window.Opened += async (_, _) =>
                {
                    var fragment = desktop.Args is [_, "--pdf-fragment", var value] ? value : null;
                    await window.LoadAsync(path,pdfFragment:fragment);
                    // A script of edits played into it (see Player), to show the editor at work.
                    if (Environment.GetEnvironmentVariable("FREESLATE_PLAY") is { Length: > 0 } script)
                        await new Player(window, script).Run();
                };
            desktop.MainWindow = window;
        }
        base.OnFrameworkInitializationCompleted();
    }
}
