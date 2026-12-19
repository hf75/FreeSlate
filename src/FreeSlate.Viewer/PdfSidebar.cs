using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Templates;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // ISO 32000, 7.7.2. The catalog sets the initial panel only. A reload
    // of the same view keeps the user's selection or explicit dismissal.
    bool settingPdfPanel;
    int panelUpdate;
    int panelChoice;
    bool panelOpen;
    string PdfTitle(string fallback) => pdfInput?.DisplayTitle is { Length:>0 } title ? title : fallback;

    void ConfigurePdfPanel(PdfInputSession owner)
    {
        var prefs=owner.Preferences;
        PdfSideButton.IsVisible=owner.Doc.PageCount>0;
        PdfOriginalZoom.IsVisible=owner.NaturalZoom.ContainsKey(Math.Max(1,owner.Current));
        PdfFullScreenButton.IsVisible=prefs.PageMode=="FullScreen" && owner.Doc.PageCount>0;
        if (owner.First)
        {
            string mode=prefs.PageMode=="FullScreen" ? prefs.NonFullScreenPageMode : prefs.PageMode;
            int choice=mode switch
            {
                "UseThumbs"=>0,"UseOutlines"=>1,"UseOC"=>2,"UseAttachments"=>3,_=>-1
            };
            panelChoice=Math.Max(choice,0);
            panelOpen=choice>=0;
        }
        ConfigurePdfWindow(owner);
        ApplyPdfPanel();
    }

    void ClearPdfPanel()
    {
        panelUpdate++;
        PdfSideBody.Content=null;
        PdfOriginalZoom.IsVisible=false;
        PdfSideButton.IsVisible=PdfFullScreenButton.IsVisible=PdfSide.IsVisible=false;
    }

    void ApplyPdfPanel(PdfAttachmentSelection? attachment=null)
    {
        settingPdfPanel=true;
        try
        {
            bool open=panelOpen && pdfInput!=null && PdfSideButton.IsVisible && WindowStatus.IsVisible;
            PdfSideButton.IsChecked=PdfSide.IsVisible=open;
            PdfSideChoice.SelectedIndex=panelChoice;
            if (open) _=FillPdfPanelAsync(attachment);
            else
            {
                panelUpdate++;
                PdfSideBody.Content=null;
            }
        }
        finally { settingPdfPanel=false; }
    }

    async void OnOriginalZoom(object? sender,RoutedEventArgs args)
    {
        if (pdfInput is not { } owner) return;
        int page=Math.Max(1,owner.Current);
        if (!owner.NaturalZoom.TryGetValue(page,out double scale)) return;
        try { await NavigatePdfAsync(new(page,"XYZ",Zoom:scale)); }
        catch (Exception ex) { if (pdfInput==owner) StatusText.Text="Vergrößerung nicht verfügbar. "+ex.Message; }
    }

    void OnPdfPanelClick(object? sender,RoutedEventArgs args)
    {
        if (pdfInput==null || settingPdfPanel) return;
        panelOpen=sender==PdfSideButton && PdfSideButton.IsChecked==true;
        ApplyPdfPanel();
    }

    void OnPdfPanelChanged(object? sender,SelectionChangedEventArgs args)
    {
        if (pdfInput==null || settingPdfPanel || PdfSideChoice.SelectedIndex is <0 or >3) return;
        panelChoice=PdfSideChoice.SelectedIndex;
        ApplyPdfPanel();
    }

    async void OnPdfFullScreen(object? sender,RoutedEventArgs args)=>await PresentPdfAsync();

    async Task FillPdfPanelAsync(PdfAttachmentSelection? attachment=null)
    {
        if (pdfInput is not { } owner || !PdfSide.IsVisible) return;
        int choice=panelChoice,ticket=++panelUpdate;
        bool Current()=>ticket==panelUpdate && owner==pdfInput && PdfSide.IsVisible;
        await owner.Gate.WaitAsync();
        try
        {
            if (!Current()) return;
            var doc=owner.Doc;
            switch (choice)
            {
                case 0:
                    PdfSideBody.Content=PreviewPanel(owner);
                    break;
                case 1:
                    var bookmarks=doc.Bookmarks;
                    PdfSideBody.Content=bookmarks.Count==0 ? EmptyPanel("Keine Lesezeichen vorhanden.") :
                        BookmarkPanel(bookmarks,(page,dest)=>_=PanelJump(owner,page,dest));
                    break;
                case 2:
                    var visible=owner.Visible.Length>0 ? owner.Visible : [Math.Max(1,owner.Current)];
                    var order=await Task.Run(()=>doc.LayerPanel(visible));
                    if (Current()) PdfSideBody.Content=LayerSidebar(owner,order);
                    break;
                case 3:
                    var files=await Task.Run(()=>doc.Attachments);
                    if (Current()) PdfSideBody.Content=AttachmentSidebar(owner,files,attachment);
                    break;
            }
        }
        catch (Exception ex) when (ex is ArgumentException or IOException or InvalidOperationException or
            InvalidDataException or UnauthorizedAccessException or NotSupportedException)
        {
            if (Current()) PdfSideBody.Content=EmptyPanel("Dieser Bereich konnte nicht angezeigt werden.");
        }
        finally { owner.Gate.Release(); }
    }

    static TextBlock EmptyPanel(string text)=>new()
    {
        Text=text,Margin=new Thickness(10,20),TextWrapping=TextWrapping.Wrap,Opacity=.8
    };

    async Task PanelJump(PdfInputSession owner,int? page,PdfDestination? destination=null)
    {
        if (page is not >0) return;
        await owner.Gate.WaitAsync();
        try
        {
            if (owner!=pdfInput) return;
            if (owner.Doc.ViewTarget(destination) is { } target) await NavigatePdfAsync(target);
            else if (view?.Scenes!=null) ScenePages.GoTo(page.Value);
            else if (scripted) await Web.InvokeScript($"freeSlateViewer.goTo({page.Value})");
        }
        catch (Exception ex) { if (owner==pdfInput) StatusText.Text="Sprungziel nicht verfügbar. "+ex.Message; }
        finally { owner.Gate.Release(); }
    }

    Control PreviewPanel(PdfInputSession owner)
    {
        var rows=new ListBox { Name="PdfSidePreviews",ItemsSource=Enumerable.Range(1,owner.Doc.PageCount).ToArray() };
        rows.ItemTemplate=new FuncDataTemplate<int>((page,_)=>
        {
            var preview=new Image { Width=166,Height=136,Stretch=Stretch.Uniform };
            var label=new TextBlock { Text=page.ToString(),HorizontalAlignment=HorizontalAlignment.Center,
                MaxWidth=183,TextTrimming=TextTrimming.CharacterEllipsis };
            int version=0;
            Bitmap? bitmap=null;
            preview.DetachedFromVisualTree+=(_,_) =>
            {
                version++;
                preview.Source=null;
                bitmap?.Dispose();
                bitmap=null;
            };
            // Only realized items request an image. Hold the session gate for
            // the entire render so that a newly opened file cannot dispose it.
            preview.AttachedToVisualTree+=async (_,_) =>
            {
                int current=++version;
                bool Active()=>version==current && owner==pdfInput;
                await owner.Gate.WaitAsync();
                try
                {
                    if (!Active()) return;
                    var (png,title)=await Task.Run(()=>
                    {
                        var scene=owner.Doc.DisplayPage(page).Scene;
                        double scale=Math.Min(240/scene.Width,196/scene.Height);
                        if (!double.IsFinite(scale) || scale<=0) throw new InvalidDataException();
                        return (SkiaScene.Png(scene,scale),owner.Doc.PageLabel(page));
                    });
                    if (!Active()) return;
                    bitmap=new Bitmap(new MemoryStream(png,false));
                    preview.Source=bitmap;
                    label.Text=title.Length==0 || title==page.ToString() ? page.ToString() : $"{title}  ·  {page}";
                }
                catch (Exception) { if (Active()) label.Text=$"Seite {page} · ohne Vorschau"; }
                finally { owner.Gate.Release(); }
            };
            return new StackPanel { Spacing=4,HorizontalAlignment=HorizontalAlignment.Center,Children={preview,label} };
        });
        rows.SelectionChanged+=(_,_) =>
        {
            if (rows.SelectedItem is int page && rows.IsEffectivelyVisible) _=PanelJump(owner,page);
        };
        return rows;
    }

    Control LayerSidebar(PdfInputSession owner,IReadOnlyList<PdfLayerEntry> order)
    {
        if (order.Count==0) return EmptyPanel("Auf den sichtbaren Seiten gibt es keine Ebenen.");
        var states=owner.Doc.Layers;
        var list=new ListBox { Name="PdfSideLayers",ItemsSource=order };
        list.ItemTemplate=new FuncDataTemplate<PdfLayerEntry>((item,_)=>
        {
            if (item==null) return new TextBlock();
            var text=new TextBlock { Text=item.Label,TextWrapping=TextWrapping.Wrap,MaxWidth=160 };
            var indent=new Thickness(Math.Min(60,12*item.Depth),0,0,0);
            if (item.LayerIndex is not int index)
            {
                text.Margin=indent;
                text.FontWeight=FontWeight.SemiBold;
                return text;
            }
            var state=states[index];
            var toggle=new CheckBox
            {
                Content=text,Margin=indent,IsChecked=state.Visible,IsEnabled=!state.Locked
            };
            toggle.Click+=async (_,_) =>
            {
                if (owner!=pdfInput) return;
                toggle.IsEnabled=false;
                await PdfInputAsync(null,null,layer:(index,toggle.IsChecked==true));
                if (owner==pdfInput && panelChoice==2) await FillPdfPanelAsync();
            };
            return toggle;
        });
        return list;
    }

    Control AttachmentSidebar(PdfInputSession owner,IReadOnlyList<PdfAttachment> files,
        PdfAttachmentSelection? attachment=null)
    {
        if (attachment!=null)
        {
            // Different annotation slots can share an FS while supplying
            // different captions. The document's file inventory stays intact.
            var entries=attachment.AttachmentIndices.Select(i=>files[i]).ToArray();
            var back=new Button { Name="PdfSideAllAttachments", Content="Alle Anhänge anzeigen" };
            back.Click+=(_,_)=>{ if (pdfInput==owner) _=FillPdfPanelAsync(); };
            DockPanel.SetDock(back,Dock.Bottom);
            var description=new TextBlock { Name="PdfSideAnnotationDescription", Text=attachment.Description,
                TextWrapping=TextWrapping.Wrap, MaxWidth=197, MaxLines=6, TextTrimming=TextTrimming.CharacterEllipsis,
                Margin=new Thickness(0,0,0,6) };
            DockPanel.SetDock(description,Dock.Top);
            Control content = entries.Length==0 ? EmptyPanel("Kein eingebetteter Anhang verfügbar.") :
                AttachmentSidebar(owner,entries);
            if (content is DockPanel panel && panel.Children.OfType<ListBox>().FirstOrDefault() is { } list)
                list.SelectedIndex=0;
            return new DockPanel { Children={back,description,content} };
        }
        if (files.Count==0) return EmptyPanel("Keine eingebetteten Dateien vorhanden.");
        var rows=new ListBox { Name="PdfSideAttachments",ItemsSource=files };
        rows.ItemTemplate=new FuncDataTemplate<PdfAttachment>((item,_)=>
        {
            if (item==null) return new TextBlock();
            var name=new TextBlock { Text=item.Name,TextWrapping=TextWrapping.Wrap,MaxWidth=197 };
            var type=new TextBlock { Text=item.RequiresRecipient ? "Zertifikat erforderlich" : item.MediaType,
                FontSize=12,Opacity=.75,MaxWidth=197,TextTrimming=TextTrimming.CharacterEllipsis };
            return new StackPanel { Spacing=3,Children={name,type} };
        });
        bool allowed=owner.Doc.AccessRights.CanCopy;
        var save=new Button { Name="PdfSideSave",Content="Anhang speichern …",IsEnabled=false,
            Margin=new Thickness(0,8,0,0),HorizontalAlignment=HorizontalAlignment.Stretch };
        bool busy=false;
        void Enable()=>save.IsEnabled=allowed && !busy && rows.SelectedItem is PdfAttachment { RequiresRecipient:false };
        rows.SelectionChanged+=(_,_)=>Enable();
        save.Click+=async (_,_) =>
        {
            if (busy || pdfInput!=owner || rows.SelectedItem is not PdfAttachment file ||
                file.RequiresRecipient || !allowed) return;
            busy=true;
            Enable();
            try
            {
                // A name supplied by the PDF must never select a host path.
                var chosen=await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
                {
                    Title="Anhang speichern",SuggestedFileName="Anhang.bin"
                });
                if (chosen?.TryGetLocalPath() is not { } target || pdfInput!=owner) return;
                await owner.Gate.WaitAsync();
                try
                {
                    if (pdfInput!=owner) return;
                    var bytes=await Task.Run(()=>owner.Doc.ReadAttachment(file.Index));
                    if (pdfInput!=owner) return;
                    await using var output=File.Open(target,FileMode.CreateNew,FileAccess.Write,FileShare.None);
                    await output.WriteAsync(bytes);
                    if (pdfInput==owner) StatusText.Text="Anhang gespeichert.";
                }
                finally { owner.Gate.Release(); }
            }
            catch (Exception ex) { if (pdfInput==owner) StatusText.Text="Anhang konnte nicht gespeichert werden. "+ex.Message; }
            finally { busy=false;Enable(); }
        };
        DockPanel.SetDock(save,Dock.Bottom);
        return new DockPanel { Children={save,rows} };
    }
}
