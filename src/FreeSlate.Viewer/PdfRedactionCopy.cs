using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    Expander RedactionPanel(Window dialog,View shown,PdfDocument doc,int count)
    {
        var labels=new CheckBox { Name="PdfRedactionPaint",Content="Ersatztexte und Grafiken aus der PDF übernehmen" };
        var confirm=new CheckBox { Name="PdfRedactionConfirm",Content="Ich habe die markierten Bereiche geprüft." };
        var save=new Button { Name="PdfRedactionSave",Content="Geschwärzte Kopie speichern …",IsEnabled=false };
        var message=new TextBlock { Name="PdfRedactionStatus",TextWrapping=TextWrapping.Wrap };
        var panel=new StackPanel
        {
            Spacing=8,Children=
            {
                new TextBlock
                {
                    Text=$"Alle {count} Markierungen anwenden, auch ausgeblendete. Die Kopie enthält nur gerasterte Seiten (144 dpi). " +
                        "Anmerkungen, Formularfelder, Anhänge, Dokumentdaten, Signaturen und Passwortschutz entfallen. " +
                        "Die Originaldatei bleibt unverändert.",
                    TextWrapping=TextWrapping.Wrap
                },
                new TextBlock
                {
                    Text="Die Schwärzung kann am Rand etwas mehr verdecken. Andere sichtbare Vorkommen bleiben erhalten. " +
                        "Prüfe jede Seite vor der Weitergabe. Auch Ersatztexte oder Grafiken können vertrauliche Angaben enthalten.",
                    TextWrapping=TextWrapping.Wrap
                },
                labels,confirm,save,message
            }
        };
        bool permitted=doc.AccessRights.CanModify && doc.SignatureRestrictions.EffectivePermission==null &&
            !doc.SignatureRestrictions.Transforms.Any(t=>t.Enforced && t.Method=="FieldMDP");
        if (!permitted)
        {
            labels.IsEnabled=confirm.IsEnabled=false;
            message.Text="Die Dokumentberechtigungen oder Signaturvorgaben erlauben diese Änderung nicht.";
        }
        labels.IsCheckedChanged+=(_,_)=>confirm.IsChecked=false;
        confirm.IsCheckedChanged+=(_,_)=>save.IsEnabled=permitted && confirm.IsChecked==true;
        save.Click+=async (_,_) =>
        {
            if (!permitted || confirm.IsChecked!=true || !panel.IsEnabled) return;
            panel.IsEnabled=false;
            try
            {
                var state=new PdfChanges(doc.CaptureLayerState(),[],PdfZoom,doc.CaptureActionState(),Digest:doc.SourceSha256);
                var paint=labels.IsChecked==true ? PdfRedactionPaint.Document : PdfRedactionPaint.Black;
                var chosen=await dialog.StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                {
                    Title="Geschwärzte Kopie speichern",FileTypeChoices=[PdfType],DefaultExtension="pdf",
                    SuggestedFileName=Path.GetFileNameWithoutExtension(shown.Path)+"-geschwärzt.pdf"
                });
                if (view!=shown || !dialog.IsVisible || chosen?.TryGetLocalPath() is not { } target) return;
                await WriteRedactionsAsync(shown with { Changes=state },target,paint);
                message.Text="Geschwärzte Kopie gespeichert. Prüfe vor der Weitergabe alle Seiten.";
            }
            catch (IOException) { message.Text="Wähle einen neuen Dateinamen in einem beschreibbaren Ordner."; }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                message.Text="Schwärzung abgebrochen. Die Kopie konnte nicht vollständig erstellt und geprüft werden.";
            }
            finally
            {
                confirm.IsChecked=false;
                panel.IsEnabled=true;
            }
        };
        return new Expander
        {
            Name="PdfRedactionCopy",Header=$"Schwärzungen anwenden ({count})",Content=panel,
            HorizontalAlignment=HorizontalAlignment.Stretch
        };
    }

    internal Task SaveRedactionsAsync(string target,PdfRedactionPaint paint)
    {
        if (view==null || !IsPdf(view.Path)) throw new InvalidOperationException("Kein PDF geöffnet.");
        return WriteRedactionsAsync(view,target,paint);
    }

    static Task WriteRedactionsAsync(View shown,string target,PdfRedactionPaint paint)=>Task.Run(()=>
    {
        using var input=File.OpenRead(shown.Source);
        using var doc=OpenPdfForOutput(shown,input);
        shown.Changes?.Apply(doc);
        using var buffer=new MemoryStream();
        int applied=doc.WriteRedactedCopy(buffer,paint,version:doc.Version=="2.0" ? "2.0" : "1.7");
        buffer.Position=0;
        using var copy=PdfDocument.Open(buffer);
        if (applied!=doc.PendingRedactionCount || copy.PageCount!=doc.PageCount ||
            copy.PendingRedactionCount!=0 || copy.Attachments.Count!=0)
            throw new InvalidDataException("Schwärzungen konnten nicht geprüft werden.");
        SavePdfCopy(target,false,buffer.WriteTo);
    });
}