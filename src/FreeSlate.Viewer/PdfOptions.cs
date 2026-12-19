using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using FreeSlate.Rendering;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    double PdfZoom => double.TryParse(ZoomExpression,
        System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double factor) ? factor : 1;

    async Task FollowPdfActionAsync(string target)
    {
        if (view is not { } shown || !IsPdf(shown.Path) || !PdfOptionsButton.IsEnabled ||
            target.Split('-') is not ["#pdf", "ocg" or "action", var p, var i] ||
            !int.TryParse(p, out int page) || !int.TryParse(i, out int annotation) ||
            page < 1 || page > pageCount || annotation < 0) return;
        PdfOptionsButton.IsEnabled = false;
        try
        {
            var (result, layers, effects, destination, values) = await Task.Run(() =>
            {
                using var doc = PdfDocument.Open(shown.Source, shown.Password);
                shown.Changes?.Apply(doc);
                var action = doc.ApplyLocalAction(page, annotation);
                return (action, doc.CaptureLayerState(), doc.CaptureActionState(), doc.ViewTarget(action.Destination),doc.CaptureFormEdits());
            });
            if (shown != view || result.Applied.Count == 0) return;
            view = shown with { Changes = new PdfChanges(layers, values, PdfZoom, effects, destination, shown.Changes?.Source) };
            await ReloadAsync();
        }
        catch (Exception ex) { StatusText.Text = $"PDF-Aktion konnte nicht ausgeführt werden. {ex.Message}"; }
        finally { PdfOptionsButton.IsEnabled = true; }
    }

    // Keep edits local to this exact revision. Recreate both render paths from
    // the same inputs so switching views and exporting cannot drop field edits.
    sealed record PdfChanges(PdfLayerState? Layers, Dictionary<string, PdfFieldEdit> Values, double Zoom = 1,
        PdfActionState? Effects = null, PdfViewTarget? Jump = null, string? Digest = null)
    {
        public string? Source { get; private set; } = Digest;

        public void Apply(PdfDocument doc)
        {
            Source ??= doc.SourceSha256;
            if (Source != doc.SourceSha256)
                throw new IOException("Die PDF-Quelldatei wurde geändert. Öffne sie erneut.");
            doc.ConfigureLayers(zoom: Zoom);
            if (Layers != null) doc.RestoreLayerState(Layers);
            if (Effects != null) doc.RestoreActionState(Effects);
            doc.ReplayFormEdits(Values);
        }
    }

    static IReadOnlyList<PageScene> PdfPages(PdfDocument doc) =>
        Enumerable.Range(1, doc.PageCount).Select(n => doc.DisplayPage(n).Scene).ToArray();

    static string PdfHtml(string source, string? password, PdfChanges? changes)
    {
        using var doc = PdfDocument.Open(source, password);
        doc.UseViewerFrame();
        changes?.Apply(doc);
        return PdfConverter.ToHtml(doc,null,Skia.PdfContentBounds.Measure);
    }

    async void OnPdfOptionsClick(object? sender, Avalonia.Interactivity.RoutedEventArgs args) =>
        await ShowPdfOptionsAsync(search: false);

    async Task ShowPdfOptionsAsync(bool search, string? selectedField = null)
    {
        if (view is not { IncompletePdf:false } shown || !IsPdf(shown.Path)) return;
        PdfOptionsButton.IsEnabled = false;
        try
        {
            using var doc = await Task.Run(() => PdfDocument.Open(shown.Source, shown.Password));
            if (view != shown) return;
            shown.Changes?.Apply(doc);
            var dialog = new Window
            {
                Title = "PDF-Optionen", Width = 560, Height = 520, MinWidth = 390, MinHeight = 340,
                WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false
            };
            var tabs = new TabControl();
            int selectedTab = -1;
            var error = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Brushes.IndianRed };
            static TextBlock Label(string text) => new() { Text = text, TextWrapping = TextWrapping.Wrap };
            static StackPanel Section() => new() { Spacing = 10, Margin = new Thickness(0, 12) };
            void AddTab(string title, Control section) => tabs.Items.Add(new TabItem { Header = title, Content = section });
            bool dirty = false;
            Func<bool> commit = () => true;
            void Jump(int? page, PdfDestination? destination = null)
            {
                if (page == null || !commit()) return;
                if (dirty) error.Text = "Übernimm zuerst deine Änderungen, damit sie beim Seitenwechsel erhalten bleiben.";
                else if (doc.ViewTarget(destination) is { } target) dialog.Close(target);
                else dialog.Close(page);
            }

            var searchArea = new DockPanel();
            var searchHeader = Section();
            var row = new DockPanel();
            var find = new Button { Content = "Suchen", Margin = new Thickness(8, 0, 0, 0) };
            DockPanel.SetDock(find, Dock.Right);
            var query = new TextBox { Name = "PdfSearch", PlaceholderText = "Text im PDF suchen" };
            row.Children.Add(find);
            row.Children.Add(query);
            var summary = Label("Durchsucht den Text der geöffneten PDF. Bilder ohne Textschicht werden übersprungen.");
            var hits = new ListBox();
            var openHit = new Button { Content = "Fundstelle öffnen", IsEnabled = false, Margin = new Thickness(0, 8, 0, 0) };
            PdfTextHit[] results = [];
            hits.SelectionChanged += (_, _) => openHit.IsEnabled = hits.SelectedIndex >= 0;
            void OpenHit()
            {
                if (hits.SelectedIndex >= 0 && hits.SelectedIndex < results.Length) Jump(results[hits.SelectedIndex].Page);
            }
            hits.DoubleTapped += (_, _) => OpenHit();
            openHit.Click += (_, _) => OpenHit();
            using var cancelSearch = new CancellationTokenSource();
            Task mediaOperation = Task.CompletedTask;
            dialog.Closed += (_, _) => cancelSearch.Cancel();
            async Task SearchAsync()
            {
                var term = query.Text?.Trim();
                if (string.IsNullOrEmpty(term) || !find.IsEnabled) return;
                find.IsEnabled = query.IsEnabled = false;
                summary.Text = "Seiten werden durchsucht …";
                hits.ItemsSource = null;
                var token = cancelSearch.Token;
                try
                {
                    // A separate interpreter keeps the UI responsive and avoids sharing mutable document caches.
                    using var original = doc.OpenSourceStream();
                    results = await Task.Run(() =>
                    {
                        using var index = PdfDocument.Open(original, shown.Password);
                        shown.Changes?.Apply(index);
                        return index.FindText(term, cancellationToken: token).Take(501).ToArray();
                    }, token);
                    if (token.IsCancellationRequested) return;
                    summary.Text = results.Length > 500 ? "Die ersten 500 Treffer" : $"{results.Length} Treffer";
                    hits.ItemsSource = results.Take(500).Select(h => $"Seite {h.Page}   ·   {h.Preview}").ToArray();
                    if (results.Length > 0) hits.SelectedIndex = 0;
                }
                catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                catch (Exception ex) { summary.Text = $"Suche fehlgeschlagen. {ex.Message}"; }
                finally { find.IsEnabled = query.IsEnabled = true; }
            }
            find.Click += async (_, _) => await SearchAsync();
            query.KeyDown += async (_, e) =>
            {
                if (e.Key != Avalonia.Input.Key.Enter) return;
                e.Handled = true;
                await SearchAsync();
            };
            searchHeader.Children.Add(row);
            searchHeader.Children.Add(summary);
            DockPanel.SetDock(searchHeader, Dock.Top);
            DockPanel.SetDock(openHit, Dock.Bottom);
            searchArea.Children.Add(searchHeader);
            searchArea.Children.Add(openHit);
            searchArea.Children.Add(hits);
            AddTab("Suche", searchArea);

            if (doc.Bookmarks.Count!=0)
                AddTab("Lesezeichen",BookmarkPanel(doc.Bookmarks,Jump));

            var (printed,propertyOwners,redactions) = await Task.Run(() =>
                (PrintedPages(doc),PropertyOwners(doc),doc.AccessRights.CanCopy ? doc.PendingRedactionCount : 0));
            if (view != shown) return;
            var visiblePages = doc.LayerConfigurations.Count == 0 && printed.Length == 0 ? [] : await VisiblePdfPages(doc.PageCount);
            if (view != shown) return;
            if (doc.LayerConfigurations.Count > 1 || doc.LayerPanel(visiblePages).Count > 0)
            {
                var stack = Section();
                var options = Section();
                void RebuildPanel()
                {
                    var boxes = new List<(int Index, CheckBox Box)>();
                    var layers = doc.Layers;
                    options.Children.Clear();
                    var order = doc.LayerPanel(visiblePages);
                    foreach (var entry in order.Take(2000))
                    {
                        if (entry.LayerIndex is not int index)
                        {
                            var heading = Label(entry.Label);
                            heading.Margin = new Thickness(entry.Depth * 14, 8, 0, 0);
                            options.Children.Add(heading);
                            continue;
                        }
                        var layer = layers[index];
                        var toggle = new CheckBox
                        {
                            Content = entry.Label, IsChecked = layer.Visible, IsEnabled = !layer.Locked,
                            Margin = new Thickness(entry.Depth * 14, 0, 0, 0)
                        };
                        boxes.Add((index, toggle));
                        toggle.Click += (_, _) =>
                        {
                            try
                            {
                                doc.SetLayerVisible(index, toggle.IsChecked == true);
                                dirty = true;
                                error.Text = "";
                            }
                            catch (InvalidOperationException) { error.Text = "Eine gesperrte Ebene verhindert die Änderung."; }
                            var states = doc.Layers;
                            foreach (var (i, box) in boxes) box.IsChecked = states[i].Visible;
                        };
                        options.Children.Add(toggle);
                    }
                    if (order.Count > 2000) options.Children.Add(Label("Die Liste zeigt die ersten 2.000 Einträge."));
                    if (order.Count == 0) options.Children.Add(Label("In dieser Konfiguration sind keine Ebenen aufgelistet."));
                }
                if (doc.LayerConfigurations.Count > 1)
                {
                    stack.Children.Add(Label("Konfiguration"));
                    var config = new ComboBox
                    {
                        ItemsSource = doc.LayerConfigurations.Select(x => x.Name.Length > 0 ? x.Name :
                            x.Index == 0 ? "Standard" : $"Konfiguration {x.Index}").ToArray(),
                        SelectedIndex = doc.ActiveLayerConfiguration, HorizontalAlignment = HorizontalAlignment.Stretch
                    };
                    config.SelectionChanged += (_, _) =>
                    {
                        if (config.SelectedIndex < 0) return;
                        doc.ConfigureLayers(config.SelectedIndex, zoom: shown.Changes?.Zoom ?? 1);
                        dirty = true;
                        RebuildPanel();
                    };
                    stack.Children.Add(config);
                }
                stack.Children.Add(options);
                RebuildPanel();
                AddTab("Ebenen", new ScrollViewer { Content = stack });
            }

            if (propertyOwners.Length > 0)
                AddTab("Objektdaten",PropertyPanel(propertyOwners,n => Jump(n)));

            if (printed.Length > 0)
                AddTab("Druckfelder",PrintFieldPanel(shown,doc,printed,visiblePages,n => Jump(n),cancelSearch.Token));

            if (doc.DisplayFields.Count > 0)
            {
                var fields = doc.DisplayFields.ToArray();
                var list = new ComboBox
                {
                    Name = "PdfFieldList", ItemsSource = fields.Select((f,i) => new PdfFieldLabel(i,f.DisplayName)).ToArray(),
                    HorizontalAlignment = HorizontalAlignment.Stretch
                };
                var controls = Section();
                var panel = Section();
                if (doc.HasXfa)
                    panel.Children.Add(Label("XFA-Formular. Die Kopie enthält PDF-Feldwerte und verknüpfte XML-Daten. XFA-Skripte bleiben deaktiviert."));
                var formulas = new CheckBox { Name = "PdfFormulas", Content = "Standardformeln und Eingabeprüfungen anwenden" };
                if (doc.HasFieldEvents)
                {
                    panel.Children.Add(formulas);
                    panel.Children.Add(Label("Nur vordefinierte Formularfunktionen werden ausgewertet. Eigene Skripte bleiben deaktiviert."));
                }
                panel.Children.Add(Label("Feld auswählen"));
                panel.Children.Add(list);
                panel.Children.Add(controls);
                if (doc.AccessRights.CanFillForms)
                {
                    var copy = new Button { Name = "PdfSaveForm", Content = "PDF mit Formularwerten speichern…" };
                    var message = Label("");
                    panel.Children.Add(copy);
                    panel.Children.Add(Label("Die neue Datei enthält auch die bisherigen Fassungen und Anhänge. Passwortfelder werden nicht mitgespeichert."));
                    panel.Children.Add(message);
                    copy.Click += async (_,_) =>
                    {
                        if (!commit()) return;
                        var state = new PdfChanges(doc.CaptureLayerState(),doc.CaptureFormEdits(),PdfZoom,
                            doc.CaptureActionState(),Digest:doc.SourceSha256);
                        copy.IsEnabled = false;
                        message.Text = "";
                        try
                        {
                            var chosen = await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                            {
                                Title = "Ausgefülltes PDF speichern",
                                FileTypeChoices = [PdfType], DefaultExtension = "pdf",
                                SuggestedFileName = $"{Path.GetFileNameWithoutExtension(shown.Path)}-ausgefüllt.pdf"
                            });
                            if (view != shown || chosen?.TryGetLocalPath() is not { } target) return;
                            await SaveFormAsync(shown with { Changes = state },target);
                            message.Text = $"Formularkopie gespeichert unter {target}";
                        }
                        catch (IOException) { error.Text = "Wähle einen neuen Dateinamen und prüfe, ob die Quelldatei unverändert ist."; }
                        catch (Exception ex) { error.Text = $"Formular konnte nicht gespeichert werden. {ex.Message}"; }
                        finally { copy.IsEnabled = true; }
                    };
                }
                bool restoring = false;
                int active = -1;
                list.SelectionChanged += (_, _) =>
                {
                    if (restoring || list.SelectedIndex < 0 || list.SelectedIndex == active) return;
                    if (!commit())
                    {
                        restoring = true;
                        list.SelectedIndex = active;
                        restoring = false;
                        return;
                    }
                    active = list.SelectedIndex;
                    commit = EditPdfField(doc,fields[active].Name,controls,error,() => dirty = true,() => formulas.IsChecked == true);
                };
                int selected = Array.FindIndex(fields, f => f.Name == selectedField);
                list.SelectedIndex = Math.Max(0,selected);
                if (selected >= 0)
                {
                    selectedTab = tabs.ItemCount;
                    dialog.Opened += (_, _) => controls.Children.OfType<TextBox>().FirstOrDefault()?.Focus();
                }
                if (doc.AccessRights.CanFillForms || doc.AccessRights.CanCopy)
                {
                    void Refresh()
                    {
                        dirty = true;
                        error.Text = "";
                        if (active >= 0)
                            commit = EditPdfField(doc,fields[active].Name,controls,error,() => dirty = true,() => formulas.IsChecked == true);
                    }
                    panel.Children.Add(new Expander
                    {
                        Name = "PdfFormFiles", Header = "Formulardaten laden und speichern",
                        HorizontalAlignment = HorizontalAlignment.Stretch,
                        Content = new FormDataControls(dialog,doc,shown.Path,() => commit(),Refresh,cancelSearch.Token)
                    });
                }
                AddTab("Formular", new ScrollViewer { Content = panel });
            }
            if (doc.Media.Count != 0)
            {
                var mediaPanel = Section();
                var entries = doc.Media.SelectMany((item, index) => item.Assets.Select((asset, part) =>
                    (item, index, asset, part))).ToArray();
                mediaPanel.Children.Add(Label("Eingebettete Medien bleiben beim Öffnen inaktiv. Externe Dateien werden nicht abgerufen."));
                if (entries.Length > 0)
                {
                    var selection = new ComboBox
                    {
                        Name = "PdfMedia", HorizontalAlignment = HorizontalAlignment.Stretch,
                        ItemsSource = entries.Select(e => $"Seite {e.item.Page}  ·  {e.item.Type}  ·  {e.item.Title}  ·  {e.asset.Name}").ToArray()
                    };
                    var description = Label("");
                    var saveSound = new Button { Name = "PdfSaveSound", Content = "Ton als WAV speichern" };
                    var locate = new Button { Content = "Zur Seite" };
                    var choices = new ComboBox { Name = "PdfMediaConfigurations", HorizontalAlignment = HorizontalAlignment.Stretch };
                    var play = new Button { Name = "PdfPlayMedia", Content = "Medium öffnen" };
                    var restriction = Label("");
                    PdfMediaPlan[] plans = [];
                    async Task PlayAsync(PdfMediaPlan selected)
                    {
                        // Only the active worker may touch this PDF while
                        // it is decoding. Closing the owner cancels the work.
                        var content = (Control)dialog.Content!;
                        content.IsEnabled = false;
                        try
                        {
                            error.Text = "";
                            restriction.Text = "Lokales Medium wird vorbereitet …";
                            await ShowMedia(dialog, doc, selected, cancelSearch.Token, password:shown.Password);
                        }
                        catch (OperationCanceledException) when (cancelSearch.IsCancellationRequested) { }
                        catch (Exception ex) { error.Text = "Medium konnte nicht geöffnet werden. " + ex.Message; }
                        finally { restriction.Text = ""; content.IsEnabled = true; }
                    }
                    play.Click += (_,_) =>
                    {
                        if (!mediaOperation.IsCompleted || (uint)choices.SelectedIndex >= plans.Length) return;
                        mediaOperation = PlayAsync(plans[choices.SelectedIndex]);
                    };
                    selection.SelectionChanged += (_, _) =>
                    {
                        if (selection.SelectedIndex < 0) return;
                        var entry = entries[selection.SelectedIndex];
                        var asset = entry.asset;
                        restriction.Text = "";
                        plans = [];
                        try
                        {
                            if (doc.AccessRights.CanCopy && doc.RequirementAssessment.CanPresent)
                            {
                                plans = doc.MediaCandidates(entry.index, MediaEnvironment(this))
                                    .Select(candidate => candidate.Plan).OfType<PdfMediaPlan>()
                                    .Where(p => p.AssetIndex == entry.part).ToArray();
                                if (plans.Length == 0) restriction.Text = "Für diese Datei ist keine lokale Wiedergabe vorgesehen.";
                            }
                            else restriction.Text = "Die Dokumentberechtigungen schränken die Wiedergabe ein.";
                        }
                        catch (Exception ex) { restriction.Text = "Medieneinstellungen nicht verfügbar. " + ex.Message; }
                        choices.ItemsSource = plans.Select(PlanName).ToArray();
                        choices.SelectedIndex = plans.Length > 0 ? 0 : -1;
                        choices.IsVisible = plans.Length > 1 || plans.Length == 1 && plans[0].Configuration.HasValue;
                        play.IsVisible = plans.Length != 0;
                        play.Content = entry.item.Type == "3D" ? "3D-Modell öffnen" : "Medium öffnen";
                        restriction.IsVisible = restriction.Text?.Length > 0;
                        saveSound.IsVisible = doc.AccessRights.CanCopy && entry.item.Type is "Sound" or "SoundAction";
                        description.Text = $"{asset.Format}  ·  {asset.Length:N0} Bytes im PDF" +
                            (asset.SampleRate != null ? $"  ·  {asset.SampleRate} Hz  ·  {asset.Channels} Kanal/Kanäle  ·  {asset.BitsPerSample} Bit" : "");
                    };
                    locate.Click += (_, _) => { if (selection.SelectedIndex >= 0) Jump(entries[selection.SelectedIndex].item.Page); };
                    saveSound.Click += async (_, _) =>
                    {
                        if (selection.SelectedIndex < 0) return;
                        var entry = entries[selection.SelectedIndex];
                        var token = cancelSearch.Token;
                        saveSound.IsEnabled = false;
                        try
                        {
                            var chosen = await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                            {
                                Title = "Ton als WAV speichern", DefaultExtension = "wav",
                                SuggestedFileName = $"Ton-Seite-{entry.item.Page}-{entry.index + 1}.wav"
                            });
                            if (token.IsCancellationRequested || chosen?.TryGetLocalPath() is not { } target) return;
                            using var original = doc.OpenSourceStream();
                            await Task.Run(() =>
                            {
                                using var source = PdfDocument.Open(original, shown.Password);
                                var data = source.ReadSoundWave(entry.index, entry.part);
                                token.ThrowIfCancellationRequested();
                                using var output = File.Open(target, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                                output.Write(data);
                            }, token);
                            error.Text = "";
                            description.Text = $"Ton gespeichert unter {target}";
                        }
                        catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                        catch (IOException) { error.Text = "Wähle einen neuen Dateinamen in einem beschreibbaren Ordner."; }
                        catch (Exception ex) { error.Text = $"Speichern fehlgeschlagen. {ex.Message}"; }
                        finally { saveSound.IsEnabled = true; }
                    };
                    selection.SelectedIndex = 0;
                    mediaPanel.Children.Add(selection);
                    mediaPanel.Children.Add(description);
                    mediaPanel.Children.Add(choices);
                    mediaPanel.Children.Add(play);
                    mediaPanel.Children.Add(restriction);
                    mediaPanel.Children.Add(locate);
                    mediaPanel.Children.Add(saveSound);
                }
                else mediaPanel.Children.Add(Label("Keine eingebettete Mediendatei gefunden."));
                AddTab("Medien", new ScrollViewer { Content = mediaPanel });
            }
            var info = Section();
            info.Children.Add(Label(doc.Title.Length > 0 ? doc.Title : Path.GetFileName(shown.Path)));
            info.Children.Add(Label($"PDF {doc.Version}   ·   {Pages(doc.PageCount)}"));
            if (doc.Author.Length > 0) info.Children.Add(Label(doc.Author));
            if (doc.HasXfa) info.Children.Add(Label((doc.UsesXfaLayout ? "Dynamisches XFA-Formular." : "XFA-Formular.") +
                (doc.Version == "2.0" ? " XFA ist in PDF 2.0 veraltet." : "") + " Skripte und externe Verweise sind deaktiviert."));
            info.Children.Add(Label($"{doc.Attachments.Count} Anhänge   ·   {doc.DisplayFields.Count} Formularfelder"));
            var boundaries=new Button
            {
                Content="Seitenrahmen und Farbauszüge…",Name="PdfBoundaries",
                IsEnabled=doc.RequirementAssessment.CanPresent
            };
            boundaries.Click+=async (_,_) =>
            {
                if (!commit()) return;
                boundaries.IsEnabled=false;
                try { await ShowPdfBoundaries(dialog,shown,doc); }
                catch (Exception ex) { error.Text="Vorschau nicht verfügbar. "+ex.Message; }
                finally { boundaries.IsEnabled=true; }
            };
            info.Children.Add(boundaries);
            info.Children.Add(new Separator());
            info.Children.Add(Label("Prüft die gespeicherte Datei anhand ausgewählter Regeln aus ISO 32000. Ein Ergebnis ohne Befund belegt keine vollständige Konformität."));
            var validate = new Button { Name = "PdfValidate", Content = "PDF prüfen" };
            var verdict = Label("");
            verdict.Name = "PdfValidationSummary";
            var findings = new ComboBox { HorizontalAlignment = HorizontalAlignment.Stretch, IsVisible = false };
            var detail = new SelectableTextBlock { TextWrapping = TextWrapping.Wrap, IsVisible = false };
            var go = new Button { Content = "Zur betroffenen Seite", IsVisible = false };
            var revisions = new ComboBox { Name = "PdfRevisions", HorizontalAlignment = HorizontalAlignment.Stretch };
            var save = new Button { Name = "PdfSaveRevision", Content = "Fassung als eigene Datei speichern" };
            var verify = new Button { Name = "PdfVerifySignatures", Content = "Signaturdaten prüfen" };
            var signatureSummary = new SelectableTextBlock { Name = "PdfSignatureSummary", TextWrapping = TextWrapping.Wrap, IsVisible = false };
            bool Earlier() => revisions.SelectedItem is PdfRevision revision && revision.Number < doc.Revisions.Count;
            void SetBusy(bool busy)
            {
                revisions.IsEnabled = !busy;
                bool canCopy = revisions.SelectedItem is PdfRevision { ByteLength: not null };
                save.IsEnabled = !busy && canCopy;
                validate.IsEnabled = verify.IsEnabled = !busy && (!Earlier() || canCopy);
            }
            if (doc.Revisions.Count > 1)
            {
                var copies = doc.Revisions.Reverse().ToArray();
                var note = Label("Frühere Fassungen können inzwischen entfernte Inhalte enthalten. Beim Speichern bleiben die Originaldaten einschließlich Anhängen erhalten.");
                revisions.ItemsSource = copies;
                revisions.ItemTemplate = new Avalonia.Controls.Templates.FuncDataTemplate<PdfRevision>((r, _) =>
                    Label($"Fassung {r.Number}" + (r.Number == copies.Length ? " (aktuell)" : "") +
                        (r.ByteLength is int bytes ? $"   ·   {bytes:N0} Bytes" : "   ·   Dateiende unklar")));
                revisions.SelectionChanged += (_, _) =>
                {
                    SetBusy(false);
                    signatureSummary.IsVisible = false;
                    signatureSummary.Text = "";
                    findings.IsVisible = detail.IsVisible = go.IsVisible = false;
                    verdict.Text = "";
                    error.Text = "";
                };
                revisions.SelectedIndex = 0;
                save.Click += async (_, _) =>
                {
                    if (revisions.SelectedItem is not PdfRevision { ByteLength: not null } selected) return;
                    var token = cancelSearch.Token;
                    SetBusy(true);
                    try
                    {
                        var file = await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                        {
                            Title = "Gespeicherte PDF-Fassung kopieren",
                            FileTypeChoices = [PdfType], DefaultExtension = "pdf",
                            SuggestedFileName = $"{Path.GetFileNameWithoutExtension(shown.Path)}-Fassung-{selected.Number}.pdf"
                        });
                        if (token.IsCancellationRequested || file?.TryGetLocalPath() is not { } target) return;
                        using var prefix = doc.OpenRevisionStream(selected.Number);
                        await Task.Run(() =>
                        {
                            using var output = File.Open(target, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                            prefix.CopyTo(output);
                        }, token);
                        verdict.Text = $"Fassung {selected.Number} gespeichert unter {target}";
                    }
                    catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                    catch (IOException) { error.Text = "Die Kopie konnte nicht angelegt werden. Wähle einen neuen Dateinamen in einem beschreibbaren Ordner."; }
                    catch (Exception ex) { error.Text = $"Speichern fehlgeschlagen. {ex.Message}"; }
                    finally { SetBusy(false); }
                };
                info.Children.Add(revisions);
                info.Children.Add(note);
                info.Children.Add(save);
            }
            IReadOnlyList<PdfValidationIssue> issues = [];
            PdfValidationIssue? SelectedIssue() => findings.SelectedIndex >= 0 && findings.SelectedIndex < issues.Count
                ? issues[findings.SelectedIndex] : null;
            findings.SelectionChanged += (_, _) =>
            {
                var issue = SelectedIssue();
                detail.IsVisible = issue != null;
                go.IsVisible = !Earlier() && issue?.Page is > 0 && issue.Page <= doc.PageCount;
                detail.Text = issue == null ? "" : $"{issue.Code}   ·   ISO 32000, {issue.Clause}\n{issue.Message}";
            };
            go.Click += (_, _) => Jump(SelectedIssue()?.Page);
            validate.Click += async (_, _) =>
            {
                if (!validate.IsEnabled) return;
                SetBusy(true);
                findings.IsVisible = detail.IsVisible = go.IsVisible = false;
                findings.ItemsSource = null;
                verdict.Text = "Die Datei wird geprüft …";
                var token = cancelSearch.Token;
                try
                {
                    var earlier = Earlier() ? (revisions.SelectedItem as PdfRevision)?.Number : null;
                    using var original = doc.OpenSourceStream();
                    var report = await Task.Run(() => earlier is int number
                        ? doc.ValidateRevision(number, shown.Password, cancellationToken: token)
                        : PdfDocument.Validate(original, shown.Password, token), token);
                    if (token.IsCancellationRequested) return;
                    issues = [.. report.Issues, .. report.PortabilityAdvice];
                    int count = issues.Count(i => i.Severity == "Error");
                    var resultText = count > 0 ? $"{count} Fehler" :
                        report.Completed ? "Keine Verstöße erkannt" : "Prüfung unvollständig";
                    if (count > 0 && !report.Completed) resultText += "   ·   Prüfung unvollständig";
                    verdict.Text = $"{resultText}\n{report.PagesExamined} von {report.PageCount} Seiten   ·   {report.ObjectsExamined} Objekte";
                    if (report.OmittedIssues > 0) verdict.Text += $"   ·   {report.OmittedIssues} weitere Meldungen";
                    if (report.PortabilityAdvice.Count > 0) verdict.Text += $"   ·   {report.PortabilityAdvice.Count} Kompatibilitätshinweise";
                    if (issues.Count == 0) return;
                    string Finding(PdfValidationIssue item, int index) =>
                        $"{index + 1}   ·   {(item.Severity == "Error" ? "Fehler" : "Hinweis")}" +
                        (item.Page.HasValue ? $"   ·   Seite {item.Page}" : "") +
                        (item.ObjectNumber.HasValue ? $"   ·   Objekt {item.ObjectNumber}" : "") +
                        (item.ByteOffset.HasValue ? $"   ·   Byte {item.ByteOffset}" : "");
                    findings.ItemsSource = issues.Select(Finding).ToArray();
                    findings.IsVisible = true;
                    findings.SelectedIndex = 0;
                }
                catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                catch (Exception ex) { verdict.Text = $"Prüfung fehlgeschlagen. {ex.Message}"; }
                finally { SetBusy(false); }
            };
            info.Children.Add(validate);
            info.Children.Add(verdict);
            info.Children.Add(findings);
            info.Children.Add(detail);
            info.Children.Add(go);
            if (doc.FormSignatureFlags.HasFlag(PdfFormSignatureFlags.AppendOnly))
                info.Children.Add(Label("Laut Formular können Signaturen ungültig werden, wenn die Datei vollständig neu geschrieben wird. Beim Speichern von Formularwerten bleibt die bisherige Fassung erhalten."));
            if (doc.Revisions.Count > 1 || doc.DisplayFields.Any(f => f.Type == "Sig"))
            {
                info.Children.Add(new Separator());
                info.Children.Add(Label("Die Prüfung vergleicht die erfassten Bytes und die Signatur. Identität, Vertrauenskette, Widerruf und rechtliche Gültigkeit bleiben ungeprüft."));
                verify.Click += async (_, _) =>
                {
                    if (!verify.IsEnabled) return;
                    var token = cancelSearch.Token;
                    SetBusy(true);
                    signatureSummary.Text = "Signaturdaten werden geprüft …";
                    signatureSummary.IsVisible = true;
                    try
                    {
                        using var prefix = Earlier() && revisions.SelectedItem is PdfRevision selected
                            ? doc.OpenRevisionStream(selected.Number) : doc.OpenSourceStream();
                        var resultText = await Task.Run(() =>
                        {
                            using var snapshot = PdfDocument.Open(prefix, shown.Password);
                            return DescribeSignatures(snapshot.Signatures, snapshot.CheckSignatureChanges());
                        }, token);
                        if (!token.IsCancellationRequested) signatureSummary.Text = resultText;
                    }
                    catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                    catch (Exception ex) { signatureSummary.Text = $"Signaturprüfung fehlgeschlagen. {ex.Message}"; }
                    finally { SetBusy(false); }
                };
                info.Children.Add(verify);
                info.Children.Add(signatureSummary);
            }
            var present = new Button { Name = "PdfPresentation", Content = "Präsentation starten (F11)" };
            present.Click += (_,_) =>
            {
                if (!commit()) return;
                if (dirty) error.Text = "Übernimm zuerst deine Änderungen, damit sie in der Präsentation sichtbar sind.";
                else dialog.Close("presentation");
            };
            info.Children.Insert(0,present);
            if (doc.Collection != null)
            {
                var portfolio = new Button { Name = "PdfPortfolio", Content = "PDF-Portfolio öffnen" };
                portfolio.Click += (_,_) =>
                {
                    if (!commit()) return;
                    if (dirty) error.Text = "Übernimm zuerst deine Änderungen, damit sie in der Vorschau sichtbar sind.";
                    else dialog.Close("portfolio");
                };
                info.Children.Insert(0,portfolio);
            }
            if (doc.AccessRights.CanCopy)
                info.Children.Insert(0,ProtectedCopyPanel(dialog,shown,doc,() => commit()));
            if (redactions>0)
                info.Children.Insert(0,RedactionPanel(dialog,shown,doc,redactions));
            info.Children.Insert(0,RevisionPanel(dialog,shown,doc,() => commit(),error));
            AddTab("Dokument", new ScrollViewer { Content = info });
            tabs.SelectedIndex = selectedTab >= 0 ? selectedTab : search || tabs.ItemCount == 2 ? 0 : 1;
            if (search) dialog.Opened += (_, _) => query.Focus();

            var buttons = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, HorizontalAlignment = HorizontalAlignment.Right };
            var reset = new Button { Content = "Zurücksetzen" };
            reset.Click += (_, _) => dialog.Close(new PdfChanges(null, [], Digest: doc.SourceSha256));
            var cancel = new Button { Content = "Abbrechen", IsCancel = true };
            cancel.Click += (_, _) => dialog.Close();
            var apply = new Button { Name = "PdfApply", Content = "Übernehmen" };
            apply.Click += (_, _) =>
            {
                if (!commit()) return;
                dialog.Close(new PdfChanges(doc.CaptureLayerState(), doc.CaptureFormEdits(), PdfZoom, doc.CaptureActionState(), Digest: doc.SourceSha256));
            };
            buttons.Children.Add(reset);
            buttons.Children.Add(cancel);
            buttons.Children.Add(apply);
            var bottom = Section();
            bottom.Children.Add(error);
            bottom.Children.Add(Label("„Übernehmen“ aktualisiert die Ansicht. Eine neue Fassung speicherst du unter „Dokument“."));
            bottom.Children.Add(buttons);
            var layout = new DockPanel { Margin = new Thickness(20, 10, 20, 6) };
            DockPanel.SetDock(bottom, Dock.Bottom);
            layout.Children.Add(bottom);
            layout.Children.Add(tabs);
            dialog.Content = layout;
            var result = await dialog.ShowDialog<object?>(this);
            // The options dialog owns the interpreter. Drain the decoder
            // before closing the original PDF stream or replacing the view.
            await mediaOperation;
            if (view != shown) return;
            if (result is "portfolio") await OpenPortfolioAsync(initial: false);
            else if (result is "presentation") await PresentPdfAsync();
            else if (result is PdfViewTarget target) await NavigatePdfAsync(target);
            else if (result is int page)
            {
                if (shown.Scenes != null) ScenePages.GoTo(page);
                else if (scripted) await Web.InvokeScript($"freeSlateViewer.goTo({page})");
            }
            if (result is PdfChanges changes)
            {
                view = shown with { Changes = changes };
                await ReloadAsync();
            }
        }
        catch (Exception ex) { StatusText.Text = $"PDF-Optionen konnten nicht geladen werden. {ex.Message}"; }
        finally { PdfOptionsButton.IsEnabled = true; }
    }

    static string DescribeSignatures(IReadOnlyList<PdfSignature> signatures, PdfSignatureChangeReport history)
    {
        if (signatures.Count == 0 && history.Status == "Unsigned") return "In dieser Fassung wurde keine gespeicherte Signatur gefunden.";
        var text = new System.Text.StringBuilder();
        foreach (var sig in signatures.Take(256))
        {
            bool timestamp = sig.SubFilter == "ETSI.RFC3161";
            string kind = timestamp ? "Dokumentzeitstempel" : "Signatur";
            string result = sig.Integrity switch
            {
                "Match" => "Signatur und erfasste Bytes stimmen überein",
                "Mismatch" => "Signatur oder Prüfsumme stimmt nicht überein",
                "InvalidByteRange" => "Ungültige Bytebereiche",
                "Malformed" => "Fehlerhafte Signaturdaten",
                "Limit" => "Verarbeitungslimit erreicht",
                _ => "Prüfung für diese Variante nicht unterstützt"
            };
            if (text.Length != 0) text.AppendLine().AppendLine();
            text.Append(kind).Append(" · ").Append(result);
            if (sig.SignedLength <= 0) continue;
            if (sig.CoveredRevision is int revision) text.AppendLine().Append($"Fassung {revision}");
            else text.AppendLine().Append("Kein bestätigtes Fassungsende");
            text.Append(sig.CoversCurrentFile ? " · bis zum Dateiende" : " · weitere Daten folgen");
            if (sig.TimestampUtc is DateTimeOffset time)
                text.AppendLine().Append($"Angegebene Zeit {time.UtcDateTime:dd.MM.yyyy HH:mm:ss} UTC (unbestätigt)");
            if (sig.ImprintMatches is bool matches)
                text.AppendLine().Append($"Dokumentprüfsumme {sig.ImprintAlgorithm} ").Append(matches ? "stimmt überein" : "weicht ab");
            if (sig.Pades is { } pades)
            {
                text.AppendLine().Append(pades.Profile == "Undetermined" ? "PAdES-Profil nicht bestimmbar" : pades.Profile);
                if (pades.Findings.Count > 0) text.Append(" · Profilvorgaben verletzt");
                if (pades.Limitations.Count > 0) text.Append(" · Angaben nur teilweise prüfbar");
                if (pades.SigningTimeUtc is DateTimeOffset stated)
                    text.AppendLine().Append($"Angegebene Signaturzeit {stated.UtcDateTime:dd.MM.yyyy HH:mm:ss} UTC (unbestätigt)");
                if (pades.Policy is { } policy)
                    text.AppendLine().Append($"Signaturrichtlinie {policy.Id} · in dieser Ansicht ungeprüft");
                if (pades.ContentTimestamp is { } content)
                    text.AppendLine().Append(content.Integrity switch
                    {
                        "Match" => "Der Zeitstempel passt zum signierten Inhalt. Die Zeit ist unbestätigt.",
                        "Mismatch" or "Malformed" => "Der Zeitstempel für den Inhalt ist ungültig.",
                        _ => "Der Zeitstempel für den Inhalt konnte nicht geprüft werden."
                    });
            }
            foreach (var token in sig.SignatureTimestamps)
                text.AppendLine().Append(token.Integrity switch
                {
                    "Match" => "Der Zeitstempel passt zum Signaturwert. Die Zeit ist unbestätigt.",
                    "Mismatch" or "Malformed" => "Die Prüfung des Signaturzeitstempels ist fehlgeschlagen.",
                    _ => "Der Signaturzeitstempel konnte nicht geprüft werden."
                });
            if (sig.CertificateSha256.Length != 0)
                text.AppendLine().Append("Zertifikat (SHA-256) ").Append(sig.CertificateSha256);
        }
        if (signatures.Count > 256) text.AppendLine().Append("Weitere Signaturen wurden nicht geprüft.");
        if (history.RevisionCount > 1 || history.Status == "NotVerified")
        {
            if (text.Length != 0) text.AppendLine().AppendLine();
            text.Append(history.Status switch
            {
                "Forbidden" => "Eine spätere Änderung verletzt die Signaturvorgaben.",
                "Permitted" => "Die erkannten Änderungen sind nach den geprüften Signaturvorgaben zulässig.",
                "Unchanged" => "Keine inhaltliche Änderung nach der Signatur erkannt.",
                "Unrestricted" => "Spätere Änderungen ohne signierte Änderungsvorgaben.",
                _ => "Die Signaturvorgaben konnten nicht vollständig geprüft werden."
            });
            if (history.Findings.Contains("SignatureRemoved"))
                text.AppendLine().Append("Eine frühere Signatur wurde entfernt oder ersetzt.");
            foreach (var group in history.Changes.Where(c => !c.Permitted).GroupBy(c => c.Revision).Take(20))
                text.AppendLine().Append($"Fassung {group.Key} · {group.Count()} unzulässige Änderungen");
        }
        return text.ToString();
    }
}
