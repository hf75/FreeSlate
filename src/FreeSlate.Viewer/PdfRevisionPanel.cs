using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    internal sealed class RevisionControls : StackPanel
    {
        readonly TextBox page = new() { Name = "PdfEditPage", Text = "1", MaxLength = 6, Width = 72 };
        readonly ComboBox rotation = new()
        {
            Name = "PdfEditRotation", ItemsSource = new[] { "Beibehalten", "0°", "90°", "180°", "270°" },
            SelectedIndex = 0, MinWidth = 144
        };
        readonly CheckBox fields = new() { Name = "PdfEditFields", Content = "Formulareingaben speichern" };
        readonly CheckBox layers = new() { Name = "PdfEditLayers", Content = "Manuelle Ebenenwahl speichern" };
        readonly CheckBox changeTitle = new() { Name = "PdfEditTitle", Content = "Dokumenttitel ändern" };
        readonly TextBox title = new() { Name = "PdfRevisionTitle", PlaceholderText = "Neuer Titel", IsEnabled = false };
        readonly int pageCount;
        internal readonly NoteControls Notes;
        internal readonly Button Save = new() { Name = "PdfSaveChanges", Content = "Neue PDF-Fassung speichern…" };
        internal readonly TextBlock Message = new() { TextWrapping = TextWrapping.Wrap };

        public RevisionControls(PdfDocument doc)
        {
            pageCount = doc.PageCount;
            Spacing = 6;
            Margin = new Thickness(6);
            bool signed = doc.Signatures.Count > 0;
            var rights = doc.AccessRights;
            bool regular = !signed && rights.CanModify;
            fields.IsVisible = rights.CanFillForms && doc.DisplayFields.Count != 0;
            layers.IsVisible = regular && doc.LayerConfigurations.Count > 0;
            fields.IsChecked = fields.IsVisible;
            layers.IsChecked = layers.IsVisible;
            changeTitle.IsVisible = title.IsVisible = regular && string.CompareOrdinal(doc.Version,"1.4") >= 0;
            changeTitle.IsCheckedChanged += (_,_) => title.IsEnabled = changeTitle.IsChecked == true;
            bool rotate = !signed && !doc.HasXfa && rights.CanAssemble;
            Children.Add(new TextBlock
            {
                Text = "Die Kopie enthält frühere Fassungen, frühere Feldwerte und Anhänge. " +
                    "Passwortfelder werden nicht neu gespeichert. Das Original bleibt unverändert.",
                TextWrapping = TextWrapping.Wrap
            });
            Children.Add(fields);
            Children.Add(layers);
            Children.Add(changeTitle);
            Children.Add(title);
            Notes = new(doc,page,PageNumber);
            if (rotate || Notes.IsVisible)
            {
                rotation.IsVisible = rotate;
                Children.Add(new TextBlock { Text = $"Seite (1 bis {pageCount})" + (rotate ? " und Drehung im Uhrzeigersinn" : "") });
                Children.Add(new StackPanel
                {
                    Orientation = Orientation.Horizontal, Spacing = 10, Children = { page,rotation }
                });
            }
            Children.Add(Notes);
            Save.IsEnabled = (rotate || Notes.CanWrite || fields.IsVisible || layers.IsVisible || title.IsVisible) &&
                doc.Revisions.Count > 0 && doc.Revisions.All(r => r.ByteLength != null);
            if (!Save.IsEnabled) Message.Text = "Für diese PDF ist keine neue Fassung verfügbar.";
            Children.Add(Save);
            Children.Add(Message);
        }

        int PageNumber() => int.TryParse(page.Text,out int number) && number >= 1 && number <= pageCount ?
            number : throw new ArgumentException($"Wähle eine Seite zwischen 1 und {pageCount}.");

        internal PdfRevisionEdit Read()
        {
            PdfPageEdit[]? edits = null;
            if (rotation.IsVisible && rotation.SelectedIndex > 0)
                edits = [new(PageNumber()) { Rotation = (rotation.SelectedIndex-1)*90 }];
            PdfMetadataEdit? metadata = null;
            if (changeTitle.IsVisible && changeTitle.IsChecked == true)
            {
                if (string.IsNullOrWhiteSpace(title.Text)) throw new ArgumentException("Gib einen neuen Titel ein.");
                metadata = new() { Titles = new Dictionary<string,string> { ["x-default"] = title.Text } };
            }
            return new PdfRevisionEdit
            {
                Notes = Notes.Editing ? [Notes.Read(PageNumber(),edits?[0].Rotation)] : null,
                Pages = edits, Metadata = metadata, SaveFormValues = fields.IsVisible && fields.IsChecked == true,
                SaveLayerChanges = layers.IsVisible && layers.IsChecked == true
            };
        }
    }

    Expander RevisionPanel(Window dialog,View shown,PdfDocument doc,Func<bool> commit,TextBlock error)
    {
        var controls = new RevisionControls(doc);
        controls.Save.Click += async (_,_) =>
        {
            if (!commit()) return;
            controls.Save.IsEnabled = false;
            controls.Message.Text = error.Text = "";
            try
            {
                var edit = controls.Read();
                var state = new PdfChanges(doc.CaptureLayerState(),doc.CaptureFormEdits(),PdfZoom,
                    doc.CaptureActionState(),Digest:doc.SourceSha256);
                var chosen = await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                {
                    Title = "Neue PDF-Fassung speichern", FileTypeChoices = [PdfType], DefaultExtension = "pdf",
                    SuggestedFileName = Path.GetFileNameWithoutExtension(shown.Path)+"-bearbeitet.pdf"
                });
                if (chosen?.TryGetLocalPath() is not { } target || !ReferenceEquals(view,shown)) return;
                await SaveRevisionAsync(shown with { Changes = state },target,edit);
                controls.Message.Text = $"Kopie gespeichert unter {target}";
            }
            catch (IOException) { error.Text = "Wähle einen neuen Dateinamen und prüfe, ob die Quelldatei unverändert ist."; }
            catch (Exception ex) { error.Text = $"Die Fassung konnte nicht gespeichert werden. {ex.Message}"; }
            finally { controls.Save.IsEnabled = true; }
        };
        return new Expander
        {
            Name = "PdfNewRevision", Header = "Änderungen in neuer Fassung speichern",
            HorizontalAlignment = HorizontalAlignment.Stretch, Content = controls
        };
    }
}
