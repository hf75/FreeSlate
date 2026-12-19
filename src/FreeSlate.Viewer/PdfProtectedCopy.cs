using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // Do not store passwords in a record, a recent-file entry or settings.
    internal sealed class CopyProtection(string user,string owner,PdfCopyPermissions permissions,bool legacy,bool links)
    {
        internal readonly string User = user, Owner = owner;
        internal readonly PdfCopyPermissions Permissions = permissions;
        internal readonly string Version = legacy ? "1.7" : "2.0";
        internal readonly bool Links = links;
    }

    internal sealed class ProtectedCopyControls : StackPanel
    {
        static TextBox Password(string name,string label) => new()
        {
            Name = name, PlaceholderText = label, PasswordChar = '●', IsUndoEnabled = false, MaxLength = 4096
        };
        static CheckBox Allow(string name,string label) => new() { Name=name, Content=label, IsChecked=true };
        internal readonly TextBox User = Password("PdfCopyUser","Passwort zum Öffnen");
        internal readonly TextBox UserAgain = Password("PdfCopyUserAgain","Passwort zum Öffnen bestätigen");
        internal readonly TextBox Owner = Password("PdfCopyOwner","Passwort für volle Rechte");
        internal readonly TextBox OwnerAgain = Password("PdfCopyOwnerAgain","Passwort für volle Rechte bestätigen");
        internal readonly ComboBox Edition = new()
        {
            Name="PdfCopyEdition", ItemsSource = new[] { "PDF 2.0 mit AES-256", "PDF 1.7 mit AES-128 für ältere Programme" },
            SelectedIndex=0, HorizontalAlignment=HorizontalAlignment.Stretch
        };
        internal readonly ComboBox Print = new()
        {
            Name="PdfCopyPrint", ItemsSource = new[] { "Drucken sperren", "Drucken mit niedriger Auflösung", "Drucken erlauben" },
            SelectedIndex=2, HorizontalAlignment=HorizontalAlignment.Stretch
        };
        internal readonly CheckBox Copy = Allow("PdfCopyExtract","Inhalte kopieren");
        internal readonly CheckBox Modify = Allow("PdfCopyEdit","Inhalte ändern und Seiten neu anordnen");
        internal readonly CheckBox Annotate = Allow("PdfCopyAnnotate","Kommentieren und Formulare ausfüllen");
        internal readonly CheckBox Links = new() { Name="PdfCopyLinks", Content="Lesezeichen und interne Links übernehmen" };
        internal readonly Button Save = new() { Name="PdfCopyProtect", Content="Geschützte Kopie speichern…", IsEnabled=false };
        internal readonly TextBlock Message = new() { TextWrapping=TextWrapping.Wrap };

        public ProtectedCopyControls()
        {
            Spacing=6;
            Margin=new Thickness(6);
            Children.Add(new TextBlock
            {
                Text="Die neue Datei enthält die sichtbaren Seiten. Formulare sind danach nicht mehr " +
                     "ausfüllbar. Frühere Fassungen, Anhänge und Signaturen entfallen.",
                TextWrapping=TextWrapping.Wrap
            });
            Children.Add(Edition);
            Children.Add(Links);
            Children.Add(new TextBlock { Text="Zwei unterschiedliche Passwörter vergeben" });
            foreach (var item in new[] { User, UserAgain, Owner, OwnerAgain })
            {
                Children.Add(item);
                item.TextChanged += (_,_) => Update();
            }
            Children.Add(new TextBlock
            {
                Text="Rechte beim Öffnen mit dem ersten Passwort. Andere Programme können diese Vorgaben ignorieren.",
                TextWrapping=TextWrapping.Wrap
            });
            Children.Add(Print);
            Children.Add(Copy);
            Children.Add(Modify);
            Children.Add(Annotate);
            Children.Add(Save);
            Children.Add(Message);
        }

        bool Ready => !string.IsNullOrEmpty(User.Text) && !string.IsNullOrEmpty(Owner.Text) && User.Text!=Owner.Text &&
                      User.Text==UserAgain.Text && Owner.Text==OwnerAgain.Text;

        void Update()
        {
            Save.IsEnabled=Ready;
            if (string.IsNullOrEmpty(User.Text) || string.IsNullOrEmpty(Owner.Text)) return;
            if (Ready) Message.Text="";
            else Message.Text=User.Text==Owner.Text ? "Die Passwörter müssen verschieden sein." :
                "Bitte beide Passwörter übereinstimmend bestätigen.";
        }

        internal void ClearSecrets()
        {
            User.Text=UserAgain.Text=Owner.Text=OwnerAgain.Text="";
            Save.IsEnabled=false;
        }

        internal CopyProtection Read()
        {
            if (!Ready) throw new InvalidOperationException("Bitte beide Passwörter prüfen.");
            var grants = Print.SelectedIndex switch
            {
                2 => PdfCopyPermissions.PrintHighQuality, 1 => PdfCopyPermissions.Print, _ => PdfCopyPermissions.None
            };
            if (Copy.IsChecked==true) grants |= PdfCopyPermissions.Copy;
            if (Modify.IsChecked==true) grants |= PdfCopyPermissions.Modify|PdfCopyPermissions.Assemble;
            if (Annotate.IsChecked==true) grants |= PdfCopyPermissions.Annotate|PdfCopyPermissions.FillForms;
            return new(User.Text!,Owner.Text!,grants,Edition.SelectedIndex==1,Links.IsChecked==true);
        }
    }

    Expander ProtectedCopyPanel(Window dialog,View shown,PdfDocument doc,Func<bool> commit)
    {
        var controls = new ProtectedCopyControls();
        dialog.Closed += (_,_) => controls.ClearSecrets();
        controls.Save.Click += async (_,_) =>
        {
            if (!commit()) return;
            controls.IsEnabled=false;
            try
            {
                var policy=controls.Read();
                var state=new PdfChanges(doc.CaptureLayerState(),doc.CaptureFormEdits(),PdfZoom,
                    doc.CaptureActionState(),Digest:doc.SourceSha256);
                var chosen=await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                {
                    Title="Geschützte PDF-Kopie speichern", FileTypeChoices=[PdfType], DefaultExtension="pdf",
                    SuggestedFileName=Path.GetFileNameWithoutExtension(shown.Path)+"-geschützt.pdf"
                });
                if (view!=shown || !dialog.IsVisible || chosen?.TryGetLocalPath() is not { } target) return;
                await WriteProtectedAsync(shown with { Changes=state },target,policy);
                controls.ClearSecrets();
                controls.Message.Text=$"Geschützte PDF-Kopie unter {target} gespeichert.";
            }
            catch (ArgumentException)
            {
                controls.Message.Text="Prüfe Zeichensatz, Länge und Unterschied der beiden Passwörter. " +
                    "PDF 2.0 erlaubt hier bis zu 127 UTF-8-Bytes und PDF 1.7 bis zu 32 PDFDocEncoding-Bytes.";
            }
            catch (IOException)
            {
                controls.Message.Text="Wähle einen neuen Dateinamen in einem beschreibbaren Ordner.";
            }
            catch (Exception)
            {
                controls.Message.Text="Die geschützte Kopie konnte nicht erstellt und geprüft werden.";
            }
            finally { controls.IsEnabled=true; }
        };
        return new Expander
        {
            Name="PdfProtectedCopy", Header="Kopie mit Passwort schützen", Content=controls,
            HorizontalAlignment=HorizontalAlignment.Stretch
        };
    }

    internal Task SaveProtectedAsync(string path,CopyProtection protection)
    {
        if (view == null || !IsPdf(view.Path)) throw new InvalidOperationException("Kein PDF geöffnet.");
        return WriteProtectedAsync(view,path,protection);
    }

    static Task WriteProtectedAsync(View shown,string path,CopyProtection policy) => Task.Run(() =>
    {
        using var input=File.OpenRead(shown.Source);
        using var doc=OpenPdfForOutput(shown,input);
        shown.Changes?.Apply(doc);
        using var encrypted=new MemoryStream();
        Skia.SkiaScene.WriteProtectedStaticCopy(doc,encrypted,policy.User,policy.Owner,policy.Permissions,
            policy.Version,includeLocalNavigation:policy.Links);
        // Keep only encrypted bytes on disk. Check both credentials before
        // committing, including the effective permissions for the new user.
        void Check(string password,string principal)
        {
            encrypted.Position=0;
            using var copy=PdfDocument.Open(encrypted,password);
            if (copy.Version!=policy.Version || copy.PageCount!=doc.PageCount ||
                copy.AccessRights.Principal!=principal || copy.Permissions!=(unchecked((int)0xfffff2c0)|(int)policy.Permissions))
                throw new InvalidDataException("Die Zugriffsrechte der Kopie konnten nicht bestätigt werden.");
        }
        Check(policy.User,"User");
        Check(policy.Owner,"Owner");
        SavePdfCopy(path,false,encrypted.WriteTo);
    });
}
