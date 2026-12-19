using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // Called with this document's input gate held. A click selects the
    // annotation, never a path or a movie with a similar display name.
    async Task OfferPdfMediaAsync(PdfInputSession session,int index)
    {
        var doc=session.Doc;
        if (!doc.AccessRights.CanCopy || !doc.RequirementAssessment.CanPresent)
        {
            StatusText.Text="Die Dokumentberechtigungen schränken die Wiedergabe ein.";
            return;
        }
        var item=doc.Media[index];
        var environment=MediaEnvironment(this);
        var plan=await Task.Run(()=>doc.MediaCandidates(index,environment)
            .Select(candidate=>candidate.Plan).FirstOrDefault(candidate=>candidate?.AssetIndex!=null));
        if (session!=pdfInput) return;
        if (plan==null)
        {
            StatusText.Text="Für diese Anmerkung ist kein unterstütztes lokales Medium verfügbar.";
            return;
        }
        var play=new Button { Name="PdfPlayLocal",Content="Wiedergeben" };
        var cancel=new Button { Name="PdfSkipLocal",Content="Abbrechen",IsCancel=true };
        var dialog=new Window
        {
            Title=item.Type=="Sound" ? "Ton wiedergeben" : "Film wiedergeben",
            Name="PdfMediaPrompt", ShowInTaskbar=false, CanResize=false, Width=420,
            SizeToContent=SizeToContent.Height, WindowStartupLocation=WindowStartupLocation.CenterOwner,
            Content=new StackPanel
            {
                Margin=new Thickness(20),Spacing=14,
                Children=
                {
                    new TextBlock { Text="Dieses Medium ist in die PDF-Datei eingebettet. Es wird nur lokal wiedergegeben.",
                        TextWrapping=TextWrapping.Wrap },
                    new TextBlock { Name="PdfMediaItem",Text=PlanName(plan),FontWeight=FontWeight.SemiBold,
                        TextWrapping=TextWrapping.Wrap,MaxLines=3,TextTrimming=TextTrimming.CharacterEllipsis },
                    new StackPanel { Orientation=Orientation.Horizontal,Spacing=8,
                        HorizontalAlignment=HorizontalAlignment.Right,Children={cancel,play} }
                }
            }
        };
        cancel.Click+=(_,_)=>dialog.Close(false);
        play.Click+=(_,_)=>dialog.Close(true);
        if (!await dialog.ShowDialog<bool>(this) || session!=pdfInput) return;
        try { await ShowMedia(this,doc,plan,CancellationToken.None,playOnReady:true); }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            if (session==pdfInput) StatusText.Text=$"Das lokale Medium konnte nicht wiedergegeben werden. {ex.Message}";
        }
    }
}
