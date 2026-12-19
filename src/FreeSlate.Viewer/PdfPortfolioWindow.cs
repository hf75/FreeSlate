using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using Avalonia.Threading;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // One separate reader per dialog. No attachment paths are sent to the OS
    // and no document action is run by a preview.
    void InitialPortfolio(PdfInputSession? owner)
    {
        if (owner?.PresentCollection == true)
            Dispatcher.UIThread.Post(() =>
            {
                if (owner == pdfInput && IsVisible) _ = OpenPortfolioAsync(initial: true);
            }, DispatcherPriority.Loaded);
    }

    async Task OpenPortfolioAsync(bool initial)
    {
        if (view is not { } shown || pdfInput == null) return;
        try
        {
            using var original = await Task.Run(() => OpenPdfForOutput(shown));
            if (view != shown || !IsVisible || !original.RequirementAssessment.CanPresent) return;
            shown.Changes?.Apply(original);
            await PdfPortfolioWindow.Browse(this, original, shown.Password, initial);
        }
        catch (Exception ex) { StatusText.Text = "Portfolio konnte nicht geöffnet werden. " + ex.Message; }
    }
}

internal sealed partial class PdfPortfolioWindow : Window
{
    const int Batch = 64;
    static readonly string[] Modes = ["D", "T", "FilmStrip", "FreeForm", "Linear", "Tree", "H"];
    static readonly string[] Labels = ["Details", "Kacheln", "Filmstreifen", "Freie Anordnung", "Einzelansicht", "Ordnerbaum", "Ausgeblendet"];
    readonly PdfDocument doc;
    readonly string? password;
    readonly PdfCollection collection;
    readonly PdfCollectionSession session;
    readonly Button levelUp = Command("Up", "Eine Ebene höher");
    readonly Button left = Command("Previous", "Zurück");
    readonly Button right = Command("Next", "Weiter");
    readonly Button earlier = Command("Earlier", "Vorherige Seite");
    readonly Button later = Command("Later", "Nächste Seite");
    readonly Button nested = Command("Open", "Portfolio öffnen");
    readonly Button reveal = Command("Reveal", "Portfolio anzeigen");
    readonly Button save = Command("Save", "Kopie speichern …");
    readonly Button close = Command("Close", "Schließen");
    readonly TextBox search = new() { Name = "PortfolioSearch", PlaceholderText = "In diesem Ordner suchen", Width = 210 };
    readonly TextBox unlock = new() { Name = "PortfolioPassword", PasswordChar = '●', Width = 160, PlaceholderText = "Passwort der PDF" };
    readonly Button retry = Command("Unlock", "Öffnen");
    readonly ComboBox layouts = new() { Name = "PortfolioLayout", ItemsSource = Labels, Width = 170 };
    readonly ComboBox split = new() { Name = "PortfolioSplit", Width = 187,
        ItemsSource = new[] { "Übereinander", "Nebeneinander", "Ohne Trennleiste" } };
    readonly ComboBox sort = new() { Name = "PortfolioSort", MaxWidth = 210, MinWidth = 110 };
    readonly Button direction = Command("Direction", "Aufsteigend");
    readonly TextBlock path = Line("Path");
    readonly TextBlock count = Line("Count");
    readonly TextBlock status = Line("Status");
    readonly TextBlock caption = Line("Caption");
    readonly Image page = new() { Name = "PortfolioImage", Stretch = Stretch.Uniform };
    readonly ScrollViewer list = new() { Name = "PortfolioEntries", HorizontalScrollBarVisibility = ScrollBarVisibility.Auto };
    readonly StackPanel metadata = new() { Name = "PortfolioMetadata", Margin = new(8), Spacing = 6 };
    readonly StackPanel navigation = new() { Spacing = 5 };
    readonly Grid main = new();
    readonly DockPanel browser = new() { ClipToBounds = true };
    readonly DockPanel preview = new() { ClipToBounds = true };
    readonly GridSplitter bar = new() { Name = "PortfolioDivider", Background = Brushes.SlateGray };
    readonly DockPanel chrome = new() { Margin = new(14) };
    readonly List<Bitmap> thumbnails = [];
    readonly List<(Image Target, int Id, bool Folder)> thumbnailRequests = [];
    readonly SemaphoreSlim busy = new(1,1);
    Bitmap? picture;
    string? childPassword;
    int batch = Batch, offset, previewNumber = 1;
    bool closed, descending, initialEmpty, refreshing, saved;
    string mode;
    string orientation;
    string[] sortKeys = [];
    internal bool Working { get; private set; }

    internal static async Task Browse(Window owner, PdfDocument document, string? password, bool initial)
    {
        var window = new PdfPortfolioWindow(document, password, initial);
        try { await window.ShowDialog(owner); }
        finally
        {
            await window.busy.WaitAsync();
            window.ReleasePictures();
            window.busy.Release();
        }
    }

    internal PdfPortfolioWindow(PdfDocument document, string? password, bool initial)
    {
        doc = document;
        this.password = password;
        session = doc.EditCollection();
        collection = doc.Collection!;
        Title = "PDF-Portfolio";
        Width = 1090; Height = 750; MinWidth = 680; MinHeight = 480;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ShowInTaskbar = false;
        mode = session.Layout == "H" && !initial ? "D" : session.Layout;
        orientation = collection.Orientation;
        initialEmpty = collection.InitialTarget == "Empty";
        layouts.SelectedIndex = Array.IndexOf(Modes,mode);
        split.SelectedIndex = orientation == "H" ? 0 : orientation == "V" ? 1 : 2;
        var ordering = session.Ordering.FirstOrDefault();
        sortKeys = session.Fields.Select(f => f.Key).ToArray();
        sort.ItemsSource = session.Fields.Select(f => f.Name).ToArray();
        sort.SelectedIndex = Array.IndexOf(sortKeys,ordering?.Key);
        descending = ordering is { Ascending: false };
        direction.Content = descending ? "Absteigend" : "Aufsteigend";
        var line = Row(levelUp, search, layouts, split, sort, direction);
        navigation.Children.Add(line);
        navigation.Children.Add(Row(path, left, count, right));
        var heading = new StackPanel { Spacing = 6 };
        heading.Children.Add(reveal);
        heading.Children.Add(navigation);
        DockPanel.SetDock(heading,Dock.Top);
        chrome.Children.Add(heading);
        var bottom = new StackPanel { Spacing = 5 };
        bottom.Children.Add(EditPanel());
        var controls = new DockPanel();
        var end = Row(save, close);
        DockPanel.SetDock(end,Dock.Right);
        controls.Children.Add(end);
        controls.Children.Add(status);
        bottom.Children.Add(controls);
        DockPanel.SetDock(bottom,Dock.Bottom);
        chrome.Children.Add(bottom);
        browser.Children.Add(list);
        var description = new ScrollViewer { Content = metadata, MaxHeight = 198 };
        DockPanel.SetDock(description,Dock.Bottom);
        preview.Children.Add(description);
        var pageTools = Row(earlier, later, nested, unlock, retry);
        DockPanel.SetDock(pageTools,Dock.Bottom);
        preview.Children.Add(pageTools);
        DockPanel.SetDock(caption,Dock.Top);
        preview.Children.Add(caption);
        preview.Children.Add(new Border { Background = Brushes.Gainsboro, Child = page, Padding = new(6) });
        main.Children.Add(browser);
        main.Children.Add(bar);
        main.Children.Add(preview);
        main.Margin = new(0,8);
        chrome.Children.Add(main);
        Content = chrome;

        Closed += (_,_) => closed = true;
        Opened += (_,_) => Dispatch(() => ShowEntries(true));
        levelUp.Click += (_,_) => Dispatch(() => Visit(session.CurrentFolderId is int f ? session.Folder(f).ParentId : null));
        reveal.Click += (_,_) => layouts.SelectedIndex = 0;
        close.Click += (_,_) => Close();
        left.Click += (_,_) => Dispatch(() => { offset = Math.Max(0,offset-batch); return ShowEntries(false); });
        right.Click += (_,_) => Dispatch(() => { offset += batch; return ShowEntries(false); });
        layouts.SelectionChanged += (_,_) =>
        {
            if (layouts.SelectedIndex < 0 || refreshing) return;
            mode = Modes[layouts.SelectedIndex];
            Dispatch(() => ShowEntries(true));
        };
        split.SelectionChanged += (_,_) =>
        {
            if (refreshing) return;
            orientation = split.SelectedIndex switch { 0 => "H", 1 => "V", _ => "N" };
            Configure();
        };
        search.TextChanged += (_,_) =>
        {
            if (!refreshing && !closed && IsVisible)
            {
                offset = 0;
                Dispatch(() => ShowEntries(false));
            }
        };
        void SortNow()
        {
            if (sort.SelectedIndex < 0 || refreshing) return;
            Dispatch(() =>
            {
                session.OrderBy([new(sortKeys[sort.SelectedIndex], !descending)]);
                offset = 0;
                return ShowEntries(false);
            });
        }
        sort.SelectionChanged += (_,_) => SortNow();
        direction.Click += (_,_) =>
        {
            descending = !descending;
            direction.Content = descending ? "Absteigend" : "Aufsteigend";
            SortNow();
        };
        earlier.Click += (_,_) => Dispatch(() => ShowPreview(previewNumber-1));
        later.Click += (_,_) => Dispatch(() => ShowPreview(previewNumber+1));
        retry.Click += (_,_) => Dispatch(() => { childPassword = unlock.Text; unlock.Text = ""; return ShowPreview(1); });
        nested.Click += (_,_) => Dispatch(async () =>
        {
            if (session.SelectedItemId is not int id) return;
            using var child = await Task.Run(() => session.OpenItem(id,childPassword));
            if (!closed && child.Collection != null && child.RequirementAssessment.CanPresent)
                await Browse(this, child, childPassword, false);
        });
    }

    static Button Command(string name, string label) =>
        new() { Content = label, Name = "Portfolio" + name, Margin = new(2), Padding = new(8,5) };
    static TextBlock Line(string name) =>
        new() { Name = "Portfolio" + name, VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap, Margin = new(4) };
    static WrapPanel Row(params Control[] children)
    {
        var row = new WrapPanel();
        foreach (var child in children) row.Children.Add(child);
        return row;
    }

    // One interpreter and one editor. Drain background rendering before their
    // owner is released. Ignore stale UI requests after the window is gone.
    async void Dispatch(Func<Task> work)
    {
        await busy.WaitAsync();
        if (closed) { busy.Release(); return; }
        Working = true;
        try
        {
            status.Text = "";
            await work();
        }
        catch (FormatException) { status.Text = "Prüfe den Wert. Zahlen benötigen einen Dezimalpunkt und Datumswerte das PDF-Format D:JJJJMMTT."; }
        catch (IOException) { status.Text = "Die Datei konnte nicht gelesen oder neu angelegt werden."; }
        catch (UnauthorizedAccessException) { status.Text = "Die Berechtigungen lassen diesen Vorgang nicht zu."; }
        catch (Exception ex) { status.Text = ex.Message; }
        finally
        {
            if (!closed)
            {
                save.IsEnabled = session.Modified;
                if (string.IsNullOrEmpty(status.Text)) status.Text = session.Modified && !saved ?
                    "Änderungen sind noch nicht in einer Kopie gespeichert." : "Die Originaldatei bleibt unverändert.";
            }
            Working = false;
            busy.Release();
        }
    }

    void ReleasePictures()
    {
        picture?.Dispose();
        picture = null;
        foreach (var image in thumbnails) image.Dispose();
        thumbnails.Clear();
    }

    void Configure()
    {
        bool hidden = mode == "H";
        navigation.IsVisible = !hidden;
        reveal.IsVisible = hidden;
        browser.IsVisible = !hidden;
        bool integrated = mode is "FilmStrip" or "Linear" or "FreeForm";
        preview.IsVisible = hidden || orientation != "N" || integrated;
        bar.IsVisible = !hidden && orientation != "N";
        bool horizontal = orientation == "H" || orientation == "N" && mode == "FilmStrip";
        double pct = collection.Divider ?? (horizontal ? 28 : 35);
        if (hidden) pct = 0;
        else if (!preview.IsVisible) pct = 100;
        var size = new GridLength(pct, GridUnitType.Star);
        var rest = new GridLength(100 - pct, GridUnitType.Star);
        var handle = new GridLength(bar.IsVisible ? 5 : 0);
        main.RowDefinitions = horizontal ? new RowDefinitions { new(size),new(handle),new(rest) } : new("*");
        main.ColumnDefinitions = horizontal ? new("*") : new ColumnDefinitions { new(size),new(handle),new(rest) };
        Grid.SetRow(bar,horizontal ? 1 : 0);
        Grid.SetColumn(bar,horizontal ? 0 : 1);
        Grid.SetRow(preview,horizontal ? 2 : 0);
        Grid.SetColumn(preview,horizontal ? 0 : 2);
        bar.ResizeDirection = horizontal ? GridResizeDirection.Rows : GridResizeDirection.Columns;
        bar.HorizontalAlignment = HorizontalAlignment.Stretch;
        bar.VerticalAlignment = VerticalAlignment.Stretch;
    }
}
