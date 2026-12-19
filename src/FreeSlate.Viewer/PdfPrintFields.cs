using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    static int[] PrintedPages(PdfDocument doc)
    {
        if (!doc.AccessRights.CanExtractForAccessibility) return [];
        try { return doc.PrintFieldPages.ToArray(); }
        catch (Exception ex) when (ex is IOException or InvalidDataException or NotSupportedException or
            InvalidOperationException or ArgumentException or OverflowException) { return []; }
    }

    Control PrintFieldPanel(View shown, PdfDocument doc, int[] pages, int[] visible, Action<int> jump,
        CancellationToken closed)
    {
        var list = new ListBox { Name = "PdfPrintFields" };
        AutomationProperties.SetName(list,"Gedruckte Formularfelder");
        var message = new TextBlock { TextWrapping = TextWrapping.Wrap };
        var page = new ComboBox
        {
            Name = "PdfPrintPage", ItemsSource = pages.Select(n => $"Seite {n}").ToArray(),
            SelectedIndex = Math.Max(0, Array.FindIndex(pages,n => visible.Contains(n))),
            HorizontalAlignment = HorizontalAlignment.Stretch
        };
        AutomationProperties.SetName(page,"Seite mit Druckfeldern");
        var open = new Button { Content = "Zur Seite", Name = "PdfShowPrintPage", Margin = new Thickness(8,0,0,0) };
        open.Click += (_,_) => { if (page.SelectedIndex >= 0) jump(pages[page.SelectedIndex]); };
        var row = new DockPanel();
        DockPanel.SetDock(open,Dock.Right);
        row.Children.Add(open);
        row.Children.Add(page);
        var head = new StackPanel { Spacing = 8, Margin = new Thickness(0,12,0,8) };
        head.Children.Add(new TextBlock
        {
            Text = "Diese Felder sind Teil des Seiteninhalts und können nicht bearbeitet werden.",
            TextWrapping = TextWrapping.Wrap
        });
        head.Children.Add(row);
        head.Children.Add(message);
        var panel = new DockPanel();
        DockPanel.SetDock(head,Dock.Top);
        panel.Children.Add(head);
        panel.Children.Add(list);

        static string Describe(PdfAccessiblePrintField item)
        {
            string type = item.Field.Role switch
            {
                "cb" => "Kontrollkästchen", "rb" => "Optionsfeld", "pb" => "Schaltfläche",
                "tv" => "Textfeld", "lb" => "Listenfeld", _ => "Formularfeld"
            };
            string value = item.Field.Checked switch
            {
                "on" => "Ausgewählt", "off" => "Nicht ausgewählt", "neutral" => "Unbestimmt", _ => item.Value
            };
            return string.Join(" · ", new[] { item.Name, type, value }.Where(s => !string.IsNullOrWhiteSpace(s)));
        }

        // Read a single page on demand. A worker owns its own interpreter,
        // so selecting a different tab cannot race layer or form edits.
        int request = 0;
        var gate = new SemaphoreSlim(1);
        async Task ReadPage()
        {
            int id = ++request;
            list.ItemsSource = null;
            if (page.SelectedIndex < 0 || closed.IsCancellationRequested) return;
            int number = pages[page.SelectedIndex];
            message.Text = "Felder werden gelesen…";
            try
            {
                await gate.WaitAsync(closed);
                try
                {
                    if (id != request || closed.IsCancellationRequested) return;
                    var state = new PdfChanges(doc.CaptureLayerState(),doc.CaptureFormEdits(),PdfZoom,
                        doc.CaptureActionState(),Digest:doc.SourceSha256);
                    var labels = await Task.Run(() =>
                    {
                        using var reader = PdfDocument.Open(shown.Source, shown.Password);
                        state.Apply(reader);
                        return reader.AccessibilityContent(number).PrintFields.Select(Describe).ToArray();
                    },closed);
                    if (id != request || closed.IsCancellationRequested) return;
                    list.ItemsSource = labels;
                    message.Text = labels.Length == 0 ? "Auf dieser Seite sind keine Druckfelder sichtbar." : "";
                }
                finally { gate.Release(); }
            }
            catch (OperationCanceledException) when (closed.IsCancellationRequested) { }
            catch (Exception)
            {
                if (id == request && !closed.IsCancellationRequested)
                    message.Text = "Die Druckfelder dieser Seite konnten nicht gelesen werden.";
            }
        }
        panel.AttachedToVisualTree += async (_,_) => await ReadPage();
        panel.DetachedFromVisualTree += (_,_) => ++request;
        page.SelectionChanged += async (_,_) => await ReadPage();
        return panel;
    }
}
