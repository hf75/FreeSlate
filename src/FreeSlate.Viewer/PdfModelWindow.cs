using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Threading;

namespace FreeSlate.Viewer;

// The only writer of 3D session state is the render worker. It coalesces
// pointer deltas while a previous frame is being rasterised. Finish drains
// the worker before the caller disposes the model and the PDF document.
sealed class PdfModelWindow : Window
{
    readonly PdfArtworkSession scene;
    readonly PdfRichMediaSession? rich;
    readonly PdfDocument document;
    readonly Image image=new() { Name="PdfModelImage",Stretch=Stretch.Uniform };
    readonly TextBlock status=new() { Name="PdfModelStatus",TextWrapping=TextWrapping.Wrap,Margin=new(8) };
    readonly ComboBox views=new() { Name="PdfModelViews",MinWidth=150,MaxWidth=340 };
    readonly ComboBox nodes=new() { Name="PdfModelNodes",MinWidth=140,MaxWidth=300 };
    readonly Button change=new() { Name="PdfModelVisibility",Content="Sichtbarkeit ändern" };
    readonly Button play=new() { Name="PdfModelPlay",Content="Animation starten" };
    readonly Button markup=new() { Name="PdfModelMarkup",Content="3D-Kommentare …",IsEnabled=false };
    bool editing;
    Task editingTask=Task.CompletedTask;
    readonly Button snapshot=new() { Name="PdfModelSnapshot",Content="Vorschaubild" };
    readonly WrapPanel tools=new() { Name="PdfModelToolbar",Margin=new(4),IsEnabled=false };
    readonly Button context=new() { Name="PdfModelPage",Content="Nur Modell" };
    readonly WrapPanel components=new() { Name="PdfModelPane",Margin=new(4),IsEnabled=false };
    readonly Stopwatch animation=new();
    readonly DispatcherTimer timer=new() { Interval=TimeSpan.FromMilliseconds(50) };
    readonly CancellationTokenSource cancel=new();
    Task rendering=Task.CompletedTask;
    Bitmap? bitmap;
    int[] nodeIndices=[];
    string[] labels=[];
    Action? requested;
    bool visible,interactive,loading,busy,showSnapshot,pending,embedded;
    Point? drag;
    double yaw,pitch,scale=1;

    // Measurement names are local to this window. This control does not
    // mutate a source PDF or the session used by the rendering worker.
    readonly ComboBox dimensions=new() { Name="PdfModelMeasurements",MinWidth=140,MaxWidth=300 };
    readonly TextBox title=new() { Name="PdfModelMeasurementTitle",Width=180,MaxLength=512 };
    readonly Button rename=new() { Name="PdfModelMeasurementRename",Content="Für diese Ansicht umbenennen" };
    readonly Dictionary<PdfArtworkMeasurement,string> names=new(ReferenceEqualityComparer.Instance);
    IReadOnlyList<PdfArtworkMeasurement> visibleMeasurements=[];

    string MeasurementName(int index)
    {
        var item=visibleMeasurements[index];
        return names.GetValueOrDefault(item) ??
            (item.Title.Length!=0 ? item.Title : item.Subtype=="3DC" ? $"3D-Kommentar {index+1}" : $"Messung {index+1}");
    }

    void ListMeasurements(bool refresh=false)
    {
        if (!refresh)
        {
            var current=scene.Measurements;
            if (current.Count==visibleMeasurements.Count &&
                current.Select((item,index)=>ReferenceEquals(item,visibleMeasurements[index])).All(b=>b)) return;
            visibleMeasurements=current;
        }
        bool show=visibleMeasurements.Count!=0;
        dimensions.IsVisible=title.IsVisible=rename.IsVisible=show;
        int selected=refresh ? dimensions.SelectedIndex : 0;
        dimensions.ItemsSource=Enumerable.Range(0,visibleMeasurements.Count)
            .Select(i=>MeasurementName(i)+" · "+visibleMeasurements[i].Label).ToArray();
        dimensions.SelectedIndex=show ? selected : -1;
        title.Text=show ? MeasurementName(selected) : "";
    }

    public PdfModelWindow(PdfDocument doc,PdfArtworkSession scene,PdfRichMediaSession? session,string? password=null)
    {
        this.scene=scene;
        document=doc;
        rich=session;
        interactive=scene.Artwork.Interactive;
        var presentation=scene.Artwork.Presentation;
        embedded=presentation.Style=="Embedded";
        tools.IsVisible=presentation.Toolbar;
        components.IsVisible=presentation.NavigationPane;
        change.IsEnabled=interactive;
        context.IsVisible=embedded;
        context.Click+=(_,_)=>Render(()=> { embedded=!embedded; showSnapshot=false; });
        Title="PDF · 3D-Ansicht";
        Width=860; Height=680; MinWidth=420; MinHeight=330;
        ShowInTaskbar=false;
        WindowStartupLocation=WindowStartupLocation.CenterOwner;
        var grid=new Grid { RowDefinitions=new("Auto,*,Auto,Auto,Auto") };
        var plane=new Border { Name="PdfModelPlane",Background=Brushes.White,Child=image,ClipToBounds=true };
        if (rich!=null)
        {
            var action=new MenuItem { Header=presentation.PassContextClick ? "Modellansicht zurücksetzen" : "Schließen" };
            action.Click+=(_,_) =>
            {
                if (!presentation.PassContextClick) Close();
                else if (scene.Active) View();
            };
            plane.ContextMenu=new ContextMenu { ItemsSource=new[] { action } };
        }
        Grid.SetRow(plane,1);
        Grid.SetRow(components,2);
        Grid.SetRow(status,3);
        grid.Children.Add(tools);
        grid.Children.Add(plane);
        grid.Children.Add(components);
        grid.Children.Add(status);
        var footer=new WrapPanel { Margin=new(4) };
        Grid.SetRow(footer,4);
        grid.Children.Add(footer);
        var toolbar=new Button { Name="PdfModelToolbarToggle",Content="Werkzeuge" };
        var pane=new Button { Name="PdfModelPaneToggle",Content="Modellbaum" };
        toolbar.Click+=(_,_)=>tools.IsVisible=!tools.IsVisible;
        pane.Click+=(_,_)=>components.IsVisible=!components.IsVisible;
        Content=grid;
        var close=new Button { Name="PdfModelClose",Content="Schließen" };
        close.Click+=(_,_)=>Close();
        var reset=new Button { Name="PdfModelReset",Content="Zurücksetzen" };
        reset.Click+=(_,_)=>View();
        var zoomIn=new Button { Name="PdfModelLarger",Content="Vergrößern" };
        var zoomOut=new Button { Name="PdfModelSmaller",Content="Verkleinern" };
        zoomIn.Click+=(_,_)=>Navigate(0,0,1.25);
        zoomOut.Click+=(_,_)=>Navigate(0,0,.8);
        zoomIn.IsEnabled=zoomOut.IsEnabled=interactive;
        var viewsList=scene.Artwork.Views.Select((v,i)=>v.Name.Length==0 ? $"Ansicht {i+1}" : v.Name).ToList();
        viewsList.Add("Modellansicht");
        views.ItemsSource=viewsList;
        views.SelectedIndex=scene.Artwork.InitialView ?? viewsList.Count-1;
        views.SelectionChanged+=(_,_)=> { if (visible && !loading) View(); };
        views.IsEnabled=scene.Artwork.Views.Count!=0;
        play.Click+=(_,_)=>Render(()=>
        {
            if (scene.Playing) { scene.Play(false); animation.Stop(); }
            else
            {
                scene.Play();
                animation.Start();
            }
        });
        markup.IsVisible=rich==null && interactive && doc.Version is "1.7" or "2.0" &&
            doc.AccessRights.CanCopy && doc.AccessRights.CanAnnotate && !doc.IsTagged && !doc.HasXfa &&
            scene.Artwork.Views.Count!=0;
        markup.Click+=(_,_)=> { if (editingTask.IsCompleted) editingTask=EditMarkup(password); };
        snapshot.IsVisible=rich!=null;
        snapshot.Click+=(_,_)=>Render(()=>showSnapshot=!showSnapshot);
        change.Click+=(_,_)=>
        {
            if ((uint)nodes.SelectedIndex>=nodeIndices.Length) return;
            int index=nodeIndices[nodes.SelectedIndex];
            Render(()=>
            {
                var part=scene.Model!.Parts[index];
                scene.SetNode(new(part.Identifier??part.Name,Visible:!scene.Poses()[index].Visible));
                showSnapshot=false;
            });
        };
        foreach (var t in new Control[] {toolbar,pane,context,close})
        {
            t.Margin=new(4);
            footer.Children.Add(t);
        }
        foreach (var t in new Control[] {reset,zoomIn,zoomOut,play,snapshot,markup})
        {
            t.Margin=new(4);
            tools.Children.Add(t);
        }
        dimensions.IsVisible=title.IsVisible=rename.IsVisible=false;
        title.IsReadOnly=!interactive;
        rename.IsEnabled=interactive;
        dimensions.SelectionChanged+=(_,_) =>
        {
            int index=dimensions.SelectedIndex;
            if ((uint)index<visibleMeasurements.Count) title.Text=MeasurementName(index);
        };
        rename.Click+=(_,_) =>
        {
            int index=dimensions.SelectedIndex;
            if ((uint)index>=visibleMeasurements.Count) return;
            var item=visibleMeasurements[index];
            if (string.IsNullOrWhiteSpace(title.Text)) names.Remove(item);
            else names[item]=title.Text.Trim();
            ListMeasurements(true);
        };
        foreach (var t in new Control[] {views,nodes,change,dimensions,title,rename})
        {
            t.Margin=new(4);
            components.Children.Add(t);
        }
        plane.PointerPressed+=(_,e)=>
        {
            if (interactive && e.GetCurrentPoint(plane).Properties.IsLeftButtonPressed)
            {
                drag=e.GetPosition(plane);
                e.Pointer.Capture(plane);
            }
        };
        plane.PointerMoved+=(_,e)=>
        {
            if (drag is not Point previous) return;
            var at=e.GetPosition(plane);
            drag=at;
            Navigate((at.X-previous.X)*.35,(at.Y-previous.Y)*.35,1);
        };
        plane.PointerReleased+=(_,e)=> { drag=null; e.Pointer.Capture(null); };
        plane.PointerCaptureLost+=(_,_)=>drag=null;
        plane.PointerWheelChanged+=(_,e)=>
        {
            Navigate(0,0,Math.Pow(1.12,Math.Clamp(e.Delta.Y,-10,10)));
            e.Handled=true;
        };
        KeyDown+=(_,e)=>
        {
            if (e.Key==Key.Escape) { Close(); return; }
            if (e.Handled || e.Source is ComboBox) return;
            switch (e.Key)
            {
                case Key.Left: Navigate(-10,0,1); break;
                case Key.Right: Navigate(10,0,1); break;
                case Key.Up: Navigate(0,-10,1); break;
                case Key.Down: Navigate(0,10,1); break;
                default: return;
            }
            e.Handled=true;
        };
        timer.Tick+=(_,_)=> { if (visible && !busy && scene.Playing && !showSnapshot) Render(); };
        Opened+=(_,_)=>
        {
            visible=true;
            status.Text="Modell wird geladen …";
            Render(()=>
            {
                showSnapshot=rich?.ShowSnapshot==true;
                if (showSnapshot)
                {
                    if (!scene.TryActivate()) return;
                }
                else scene.Activate();
                if (scene.Playing) scene.Play(false);
                // PRC representation items can have the same caption and
                // different instance IDs. Never expose the binary ID as UI.
                var parts=scene.Model!.Parts;
                nodeIndices=Enumerable.Range(0,parts.Count)
                    .Where(i=>parts[i].Name.Length!=0)
                    .DistinctBy(i=>parts[i].Identifier??parts[i].Name,StringComparer.Ordinal).ToArray();
                var counts=nodeIndices.GroupBy(i=>parts[i].Name,StringComparer.Ordinal)
                    .ToDictionary(g=>g.Key,g=>g.Count(),StringComparer.Ordinal);
                var seen=new Dictionary<string,int>(StringComparer.Ordinal);
                labels=nodeIndices.Select(i=>
                {
                    var name=parts[i].Name;
                    if (counts[name]==1) return name;
                    int at=seen[name]=seen.GetValueOrDefault(name)+1;
                    return $"{name} ({at}/{counts[name]})";
                }).ToArray();
            },true);
            timer.Start();
        };
        Closed+=(_,_)=>
        {
            visible=false;
            timer.Stop();
            cancel.Cancel();
            image.Source=null;
            bitmap?.Dispose();
            bitmap=null;
        };
    }


    // Suggest the centre of a visible primitive. The editor exposes both
    // world positions explicitly, including for models with no visible mesh.
    PdfArtworkNoteAnchor SuggestAnchor(CancellationToken token)
    {
        if (document.Version=="2.0" && document.AccessRights.CanModify)
        {
            var poses=scene.Poses();
            int left=8192;
            for (int i=0;i<poses.Count && left>0;i++)
            {
                token.ThrowIfCancellationRequested();
                if (!poses[i].Visible) continue;
                foreach (var mesh in scene.Model!.Parts[i].Meshes)
                {
                    if (--left<=0) break;
                    for (int at=0;at<mesh.Indices.Count && --left>0;at+=mesh.Stride)
                    {
                        var local=default(PdfPoint3);
                        for (int j=0;j<mesh.Stride;j++)
                            local+=mesh.Positions[mesh.Indices[at+j]];
                        var point=poses[i].World.Point(local*(1d/mesh.Stride));
                        var projected=scene.Project(point);
                        if (!projected.Visible) continue;
                        var offset=(scene.Camera.X+scene.Camera.Y)*(scene.Projection.Perspective
                            ? Math.Max(1e-8,scene.Camera.Inverse().Point(point).Z*.1) : 1);
                        var end=point+offset;
                        if (!scene.Project(end).Visible) end=scene.Project(point-offset).Visible ? point-offset : point;
                        return new(point,end);
                    }
                }
            }
        }
        return new(default,new(1,1,0));
    }

    async Task EditMarkup(string? password)
    {
        if (!visible || busy || editing || pending || !scene.AtPreset || scene.Playing || !markup.IsVisible) return;
        editing=true;
        markup.IsEnabled=tools.IsEnabled=components.IsEnabled=context.IsEnabled=false;
        try
        {
            var token=cancel.Token;
            var (items,suggestion)=await Task.Run(()=>
            {
                var values=document.ArtworkMarkups(scene.Artwork.MediaIndex,scene.Current!,token)
                    .Where(x=>x.Kind!=PdfArtworkMarkupKind.Projection || document.AccessRights.CanModify)
                    .Take(10001).ToArray();
                if (values.Length>10000) throw new InvalidDataException("Zu viele 3D-Kommentare in dieser Ansicht.");
                return (values,SuggestAnchor(token));
            },token);
            token.ThrowIfCancellationRequested();
            var dialog=new PdfModelMarkupWindow(document,scene,password,items,suggestion,token);
            try { await dialog.ShowDialog(this); }
            finally { await dialog.Finish(); }
        }
        catch (OperationCanceledException) when (!visible) { }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            if (visible) status.Text="3D-Kommentare sind nicht verfügbar. "+ex.Message;
        }
        finally
        {
            editing=false;
            if (visible)
            {
                tools.IsEnabled=components.IsEnabled=context.IsEnabled=scene.Active;
                markup.IsEnabled=scene.AtPreset && !scene.Playing;
            }
        }
    }

    void View()
    {
        int selected=views.SelectedIndex;
        if (selected<0 || !scene.Active) return;
        Render(()=>
        {
            int? index=selected<scene.Artwork.Views.Count?selected:null;
            if (index is int i && rich!=null) rich.SelectView(i);
            scene.SelectView(index);
            showSnapshot=index!=null && rich?.ShowSnapshot==true;
        });
    }

    void Navigate(double x,double y,double z)
    {
        if (!visible || !interactive || loading || editing) return;
        yaw+=x;
        pitch+=y;
        scale=Math.Clamp(scale*z,1e-4,1e4);
        if (busy) { pending=true; return; }
        var (a,b,factor)=(yaw,pitch,scale);
        yaw=pitch=0;
        scale=1;
        pending=false;
        Render(()=> { scene.Navigate(a,b,scale:factor); showSnapshot=false; });
    }

    void Render(Action? update=null,bool first=false)
    {
        if (!visible || editing) return;
        if (busy)
        {
            // Animated frames leave controls enabled. Queue the user's
            // command behind that frame, then draw it before the next tick.
            if (!loading && update!=null && requested==null)
            {
                requested=update;
                tools.IsEnabled=components.IsEnabled=false;
            }
            return;
        }
        busy=true;
        markup.IsEnabled=false;
        loading=first;
        if (update!=null) tools.IsEnabled=components.IsEnabled=false;
        rendering=Draw(update,first);
    }

    async Task Draw(Action? update,bool first)
    {
        try
        {
            var box=scene.Artwork.Rectangle;
            int edge=update==null?720:1152;
            double fit=edge/Math.Max(box.Width,box.Height);
            int w=Math.Max(1,(int)Math.Round(box.Width*fit));
            int h=Math.Max(1,(int)Math.Round(box.Height*fit));
            var token=cancel.Token;
            var data=await Task.Run(()=>
            {
                update?.Invoke();
                if (scene.Playing)
                {
                    scene.Tick(animation.Elapsed.TotalSeconds);
                    if (!scene.Playing) animation.Reset();
                }
                token.ThrowIfCancellationRequested();
                var poster=showSnapshot && rich?.View is int view
                    ? document.RichSnapshot(scene.Artwork.MediaIndex,view) : null;
                if (poster==null && embedded)
                {
                    var page=document.DisplayPage(document.Media[scene.Artwork.MediaIndex].Page);
                    return MainWindow.MediaBitmap(page.Scene,edge,edge);
                }
                var frame=poster??scene.Scene(w,h,token);
                return MainWindow.MediaBitmap(frame,w,h);
            },token);
            if (!visible) return;
            var next=new Bitmap(new MemoryStream(data,false));
            image.Source=next;
            bitmap?.Dispose();
            bitmap=next;
            if (first && !scene.Active)
            {
                interactive=tools.IsVisible=components.IsVisible=context.IsVisible=false;
                status.Text="Gespeichertes Vorschaubild · Der Modelltyp wird lokal nicht unterstützt.";
                return;
            }
            if (first)
            {
                nodes.ItemsSource=labels;
                if (labels.Length!=0) nodes.SelectedIndex=0;
                nodes.IsVisible=change.IsVisible=labels.Length>0;
            }
            if (first || update!=null) ListMeasurements();
            context.Content=embedded?"Nur Modell":"Auf Seite";
            play.IsVisible=scene.CanPlay;
            play.Content=scene.Playing?"Pausieren":"Animation starten";
            snapshot.IsVisible=scene.View!=null && rich?.ShowSnapshot==true;
            snapshot.Content=showSnapshot?"Modell":"Vorschaubild";
            string help=interactive?"Ziehen zum Drehen · Mausrad zum Zoomen":"Feste Ansicht";
            string comments=string.Join(" · ",scene.Comments.Take(3).Select(c=>c.Text));
            string warnings=string.Join(" · ",scene.Model!.Warnings.Take(3));
            string stale=scene.ChangedComments.Count>0
                ? "Das 3D-Modell hat sich seit der Erstellung eines Kommentars geändert." : "";
            status.Text=string.Join("  ·  ",new[]{stale,help,$"{scene.Zoom:P0}",comments,warnings}.Where(s=>s.Length!=0));
        }
        catch (OperationCanceledException) when (!visible) { }
        catch (Exception ex)
        {
            timer.Stop();
            status.Text="3D-Ansicht nicht verfügbar. "+ex.Message;
        }
        finally
        {
            busy=loading=false;
            if (visible && scene.Active && requested is { } command)
            {
                requested=null;
                Render(command);
            }
            else if (visible)
            {
                tools.IsEnabled=components.IsEnabled=scene.Active;
                markup.IsEnabled=scene.AtPreset && !scene.Playing && !pending;
                if (pending && scene.Active) Dispatcher.UIThread.Post(()=>Navigate(0,0,1));
            }
        }
    }

    internal async Task Finish()
    {
        try { await Task.WhenAll(rendering,editingTask); }
        finally { cancel.Dispose(); }
    }
}
