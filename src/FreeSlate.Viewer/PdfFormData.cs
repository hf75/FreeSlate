using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    internal sealed class FormDataControls : StackPanel
    {
        static readonly FilePickerFileType Fdf = new("Formulardaten (FDF)") { Patterns = ["*"+PdfFdfDocument.FileExtension],
            MimeTypes = [PdfFdfDocument.MediaType,PdfFdfDocument.LegacyMediaType] };
        static readonly FilePickerFileType Xfdf = new("XML-Formulardaten (XFDF)") { Patterns = ["*.xfdf"] };
        readonly PdfDocument document;
        readonly Func<bool> commit;
        readonly Action refresh;
        internal readonly TextBlock Message = new() { TextWrapping = TextWrapping.Wrap, Name = "PdfFormDataMessage" };

        internal FormDataControls(Window dialog, PdfDocument doc, string path, Func<bool> commit,
            Action refresh, CancellationToken closed)
        {
            document = doc;
            this.commit = commit;
            this.refresh = refresh;
            Spacing = 8;
            var buttons = new WrapPanel { Orientation = Orientation.Horizontal, ItemSpacing = 8, LineSpacing = 6 };
            if (doc.AccessRights.CanFillForms)
            {
                var load = new Button { Content = "Werte laden…", Name = "PdfImportValues" };
                buttons.Children.Add(load);
                load.Click += async (_,_) =>
                {
                    if (!IsEnabled) return;
                    IsEnabled = false;
                    Message.Text = "";
                    try
                    {
                        var files = await dialog.StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
                        {
                            Title = "Formularwerte aus einer lokalen Datei laden",
                            FileTypeFilter = [Fdf,Xfdf], AllowMultiple = false
                        });
                        if (closed.IsCancellationRequested || files.Count != 1) return;
                        var source = files[0];
                        bool xml = Extension(source.Name);
                        await using var input = await source.OpenReadAsync();
                        if (!closed.IsCancellationRequested) LoadValues(input,xml);
                    }
                    catch (Exception)
                    {
                        Message.Text = "Die Formulardaten konnten nicht geladen werden. Prüfe Dateiformat und Feldnamen.";
                    }
                    finally { IsEnabled = true; }
                };
                Children.Add(Notice("Geladene Werte ersetzen passende Felder im geöffneten Formular. Verknüpfungen und Skripte bleiben inaktiv."));
            }
            if (doc.AccessRights.CanCopy)
            {
                var save = new Button { Content = "Werte speichern…", Name = "PdfExportValues" };
                buttons.Children.Add(save);
                save.Click += async (_,_) =>
                {
                    if (!IsEnabled) return;
                    IsEnabled = false;
                    Message.Text = "";
                    try
                    {
                        var file = await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                        {
                            Title = "Formularwerte als neue Datei speichern",
                            FileTypeChoices = [Fdf,Xfdf], DefaultExtension = PdfFdfDocument.FileExtension[1..],
                            SuggestedFileName = Path.GetFileNameWithoutExtension(path)+"-Werte.fdf"
                        });
                        if (closed.IsCancellationRequested || file?.TryGetLocalPath() is not { } target) return;
                        SaveValues(target);
                    }
                    catch (IOException) { Message.Text = "Wähle einen neuen Dateinamen in einem beschreibbaren Ordner."; }
                    catch (Exception) { Message.Text = "Die Formularwerte konnten nicht als FDF oder XFDF gespeichert werden."; }
                    finally { IsEnabled = true; }
                };
                Children.Add(Notice("FDF und XFDF speichern die exportierbaren Werte unverschlüsselt. Passwortfelder werden ausgelassen."));
            }
            Children.Add(buttons);
            Children.Add(Message);
        }

        static TextBlock Notice(string text) => new() { Text = text, TextWrapping = TextWrapping.Wrap };

        static bool Extension(string name) => Path.GetExtension(name).ToLowerInvariant() switch
        {
            ".fdf" => false, ".xfdf" => true,
            _ => throw new ArgumentException("Expected an FDF or XFDF file.")
        };

        internal void LoadValues(Stream input, bool xml)
        {
            if (!commit()) return;
            if (xml)
            {
                document.ReadXfdf(input);
                Message.Text = "XFDF-Werte geladen.";
            }
            else
            {
                var data = document.ReadFdf(input);
                int fields = data.Fields.Count(f => f.Values != null || f.RichText != null);
                Message.Text = fields == 0 ? "Die FDF-Datei enthält keine Feldwerte." : "FDF-Werte geladen.";
                if (data.Status.Length > 0) Message.Text += "\nMeldung aus der FDF-Datei\n"+data.Status;
            }
            refresh();
        }

        internal void SaveValues(string target)
        {
            bool xml = Extension(target);
            if (!commit()) return;
            if (xml)
            {
                using var buffer = new MemoryStream();
                document.WriteXfdf(buffer);
                using var output = File.Open(target,FileMode.CreateNew,FileAccess.Write,FileShare.None);
                buffer.WriteTo(output);
            }
            else document.WriteFdfFile(target);
            Message.Text = xml ? "XFDF-Datei gespeichert." : "FDF-Datei gespeichert.";
        }
    }
}
