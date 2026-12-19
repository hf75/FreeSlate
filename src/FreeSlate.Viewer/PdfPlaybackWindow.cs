using System.Globalization;
using System.Text;
using System.Security.Cryptography;
using System.Text.Json;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform;
using Avalonia.Threading;
using FreeSlate.Rendering;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    static PdfMediaEnvironment MediaEnvironment(Window owner)
    {
        var env=new PdfMediaEnvironment();
        var screens=owner.Screens.All.Select(s=>new PdfMediaMonitor(
            new(s.Bounds.X,s.Bounds.Y,s.Bounds.Width,s.Bounds.Height),32,s.IsPrimary)).ToArray();
        var box=new PdfViewBox(owner.Position.X,owner.Position.Y,
            owner.Bounds.Width*owner.RenderScaling,owner.Bounds.Height*owner.RenderScaling);
        string[] types=[..env.Players[0].Types,"audio/flac","audio/mpeg","audio/mp3","audio/aac",
            "audio/mp4","audio/ogg","audio/webm","video/mp4","video/quicktime","video/ogg","video/webm"];
        return env with { Players=[new(env.Viewer,types)],Monitors=screens,Windows=[0,1,3],
            FloatingFrame=new(0,0,0,130*owner.RenderScaling),
            Application=box.Width>0 && box.Height>0?box:null,Document=box.Width>0 && box.Height>0?box:null };
    }

    static string PlanName(PdfMediaPlan p)
    {
        var prefix=p.Configuration is int c && p.Instance is int i ?
            $"Konfiguration {c+1} · Element {i+1}  " : "";
        return $"{prefix}{p.Name}  {p.ContentType}".Trim();
    }

    static async Task ShowMedia(Window owner, PdfDocument doc, PdfMediaPlan plan, CancellationToken token,
        bool playOnReady=false,string? password=null)
    {
        int index=plan.MediaIndex;
        var item=doc.Media[index];
        if (item.Type=="Screen" && !await AuthorizePlaybackWindow(owner,plan.Window,token)) return;
        using var session=item.Type=="RichMedia"?doc.OpenRichMedia(index):null;
        session?.Activate(plan.Configuration);
        bool model=item.Type=="3D" || session!=null && plan.Configuration is int c && plan.Instance is int j &&
            session.Media.Configurations[c].Instances[j].Subtype=="3D";
        if (model)
        {
            using var artwork=doc.OpenArtwork(index,configuration:plan.Configuration,instance:plan.Instance);
            var modal=new PdfModelWindow(doc,artwork,session,password);
            PositionRich(owner,modal,artwork.Artwork.Presentation);
            try { await modal.ShowDialog(owner); }
            finally { await modal.Finish(); }
            return;
        }
        token.ThrowIfCancellationRequested();
        var source=await Task.Run(()=>
        {
            if (item.Type=="Screen" && plan.AssetIndex is int id && plan.ContentType=="application/pdf" &&
                item.Assets[id].Format=="Form")
            {
                var form=doc.MediaFormScene(index,id);
                return new PdfMediaPayload("image/png",MediaBitmap(form,1280,960),new(null));
            }
            return doc.ReadPlaybackSource(plan);
        },token);
        token.ThrowIfCancellationRequested();
        RichLayers? layers=null;
        if (session!=null)
        {
            var presentation=session.Media.Presentation;
            layers=await Task.Run(()=>
            {
                var page=presentation.Style=="Embedded" ? doc.RichBackdrop(index) : null;
                var snapshot=session.ShowSnapshot ? doc.RichSnapshot(index,session.View!.Value) : null;
                return new RichLayers(page==null ? null : MediaBitmap(page.Scene,1600,1200),
                    page?.Bounds,page?.Scene.Width??0,page?.Scene.Height??0,
                    snapshot==null ? null : MediaBitmap(snapshot,1280,960),presentation.PassContextClick);
            },token);
            token.ThrowIfCancellationRequested();
        }
        var player=new LocalMediaWindow(plan,source,playOnReady,layers,item.Type=="Screen" && plan.Window.Kind==1);
        if (session!=null) PositionRich(owner,player,session.Media.Presentation);
        else PositionPlayer(owner,player,plan.Window);
        if (item.Type=="Movie")
        {
            // Asynchronous movies leave the owner interactive immediately.
            // Lifetime remains tied to the document and owning window.
            await player.ShowMovie(owner,doc.MediaLifetime,token);
            return;
        }
        using (player) await player.ShowDialog(owner);
    }

    // Window requests use unrotated default user units. The document's
    // presentation area is the owner client area, independent of page zoom.
    internal static void PositionRich(Window owner,Window player,PdfRichPresentation presentation)
    {
        if (presentation.Style!="Windowed") return;
        const double unit=96.0/72;
        var origin=owner.PointToScreen(new Point(0,0));
        double w=owner.ClientSize.Width,h=owner.ClientSize.Height;
        if (!(w>0 && h>0)) return;
        var window=presentation.Window;
        var frame=window.Place(new(0,0,w/unit,h/unit));
        player.MinWidth=Math.Min(w,window.Width.Min*unit);
        player.MinHeight=Math.Min(h,window.Height.Min*unit);
        player.MaxWidth=Math.Min(w,window.Width.Max*unit);
        player.MaxHeight=Math.Min(h,window.Height.Max*unit);
        player.Width=frame.Width*unit;
        player.Height=frame.Height*unit;
        player.WindowStartupLocation=WindowStartupLocation.Manual;
        double scale=owner.RenderScaling;
        player.Position=new(origin.X+(int)Math.Round(frame.Left*unit*scale),
                            origin.Y+(int)Math.Round(frame.Top*unit*scale));
        bool adjusting=false;
        void Constrain()
        {
            if (adjusting || !player.IsVisible) return;
            var at=player.Position;
            var maxX=origin.X+(int)Math.Round(Math.Max(0,w-player.ClientSize.Width)*scale);
            var maxY=origin.Y+(int)Math.Round(Math.Max(0,h-player.ClientSize.Height)*scale);
            var next=new PixelPoint(Math.Clamp(at.X,origin.X,maxX),Math.Clamp(at.Y,origin.Y,maxY));
            if (at==next) return;
            adjusting=true;
            try { player.Position=next; }
            finally { adjusting=false; }
        }
        player.PositionChanged+=(_,_)=>Constrain();
        player.SizeChanged+=(_,_)=>Constrain();
    }

    // PDF window coordinates use physical pixels. Keep the application
    // controls reachable even for an off-screen request or a very small D.
    internal static void PositionPlayer(Window owner,Window player,PdfMediaWindow window)
    {
        if (window is not { Kind:0, Bounds:{ } frame } || frame.Width<=0 || frame.Height<=0) return;
        var screens=owner.Screens.All;
        if (screens.Count==0) return;
        var screen=screens.MaxBy(s=>
        {
            var r=s.WorkingArea;
            return Math.Max(0,Math.Min(r.Right,frame.Left+frame.Width)-Math.Max(r.X,frame.Left))*
                   Math.Max(0,Math.Min(r.Bottom,frame.Top+frame.Height)-Math.Max(r.Y,frame.Top));
        })!;
        double scale=screen.Scaling;
        var area=screen.WorkingArea;
        if (scale<=0 || area.Width<=0 || area.Height<=0) return;
        player.Width=Math.Max(player.MinWidth,Math.Min(frame.Width,area.Width)/scale);
        // Screen plans include the host controls in their initial bounds.
        // Movie and rich-media plans have separate sizing rules.
        double extra=window.Frame==default?130*scale:0;
        player.Height=Math.Max(player.MinHeight,Math.Min(frame.Height+extra,area.Height)/scale);
        double x=Math.Clamp(frame.Left,area.X,Math.Max(area.X,area.Right-player.Width*scale));
        double y=Math.Clamp(frame.Top,area.Y,Math.Max(area.Y,area.Bottom-player.Height*scale));
        player.WindowStartupLocation=WindowStartupLocation.Manual;
        player.Position=new PixelPoint((int)Math.Round(x),(int)Math.Round(y));
        player.CanResize=window.Resize!=0;
        if (window is not { Resize:1, Width:>0, Height:>0 }) return;
        // The size in D excludes the host controls. Apply the ratio only
        // on user resizes. The owner can move freely after placement.
        bool adjusting=false;
        var previous=frame;
        player.SizeChanged+=(_,_)=>
        {
            if (adjusting || !player.IsVisible || player.WindowState!=WindowState.Normal) return;
            double pixels=player.RenderScaling;
            var bounds=player.Bounds;
            if (pixels<=0 || bounds.Width<=0 || bounds.Height<=0) return;
            var requested=new PdfViewBox(0,0,bounds.Width*pixels,bounds.Height*pixels);
            var target=window.ConstrainResize(requested,previous);
            if (target.Width<player.MinWidth*pixels || target.Height<player.MinHeight*pixels ||
                target.Width>area.Width || target.Height>area.Height) return;
            previous=target;
            if (Math.Abs(target.Width-requested.Width)<1 && Math.Abs(target.Height-requested.Height)<1) return;
            adjusting=true;
            try
            {
                player.Width=target.Width/pixels;
                player.Height=target.Height/pixels;
            }
            finally { adjusting=false; }
        };
    }

    // Keep host identification visible and isolate the untrusted title
    // from native window text. Never use document text as web content.
    internal static async Task<bool> AuthorizePlaybackWindow(Window owner,PdfMediaWindow window,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (window.Kind is not (0 or 1)) return window.Kind==3;
        bool full=window.Kind==1;
        var accept=new Button { Name="PdfGrantMediaWindow",Content=full?"Vollbild zulassen":"Fenster zulassen" };
        var cancel=new Button { Name="PdfCancelMediaWindow",Content="Abbrechen",IsCancel=true };
        var dialog=new Window
        {
            Name="PdfMediaWindowPermission",Title="PDF · Lokale Wiedergabe",CanResize=false,ShowInTaskbar=false,
            Width=420,SizeToContent=SizeToContent.Height,WindowStartupLocation=WindowStartupLocation.CenterOwner,
            Content=new StackPanel
            {
                Margin=new Thickness(20),Spacing=14,
                Children=
                {
                    new TextBlock
                    {
                        Text=full?"Dieses PDF möchte ein Medium im Vollbild zeigen. Mit Esc kehrst du zum Fenster zurück."
                            :"Dieses PDF möchte ein Medium in einem eigenen Fenster zeigen. Mit Esc schließt du das Fenster.",
                        TextWrapping=TextWrapping.Wrap
                    },
                    new StackPanel { Orientation=Orientation.Horizontal,Spacing=8,
                        HorizontalAlignment=HorizontalAlignment.Right,Children={cancel,accept} }
                }
            }
        };
        cancel.Click+=(_,_)=>dialog.Close(false);
        accept.Click+=(_,_)=>dialog.Close(true);
        using var registration=token.Register(()=>Dispatcher.UIThread.Post(()=>
        {
            if (dialog.IsVisible) dialog.Close(false);
        }));
        return await dialog.ShowDialog<bool>(owner) && !token.IsCancellationRequested;
    }

    internal static string PlaybackTitle(PdfMediaWindow window)
    {
        const string label="PDF · Lokale Wiedergabe";
        if (!window.TitleBar || string.IsNullOrWhiteSpace(window.Title)) return label;
        var text=new StringBuilder();
        foreach (var rune in window.Title.EnumerateRunes())
        {
            if (text.Length>=100) break;
            if (Rune.GetUnicodeCategory(rune) is UnicodeCategory.Control or UnicodeCategory.Format or
                UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator) continue;
            text.Append(rune.ToString());
        }
        string title=text.ToString().Trim();
        return title.Length==0?label:label+" · \u2068"+title+"\u2069";
    }

    internal static byte[] MediaBitmap(PageScene scene,int width,int height)
    {
        double fit=Math.Min(width/scene.Width,height/scene.Height);
        if (!double.IsFinite(fit) || fit<=0) throw new InvalidDataException("Ungültige Bildgröße.");
        return SkiaScene.Png(scene,.75*fit);
    }

    // Only the fixed, local player receives data. No document text, URLs or
    // scripts are added to its HTML. The profile does not serve the main viewer.
    sealed record RichLayers(byte[]? Page,PdfViewBox? Bounds,double Width,double Height,
        byte[]? Snapshot,bool PassContextClick);

    sealed class LocalMediaWindow : Window, IDisposable
    {
        readonly PdfMediaPlan plan;
        readonly PdfMediaPayload source;
        readonly NativeWebView browser=new() { Focusable=true };
        readonly TextBlock status=new() { Margin=new Thickness(10,6),TextWrapping=TextWrapping.Wrap };
        readonly bool playOnReady;
        bool initial=true,loaded,configured,closed;

        internal LocalMediaWindow(PdfMediaPlan plan,PdfMediaPayload source,bool playOnReady,RichLayers? layers,bool fullScreen)
        {
            this.playOnReady=playOnReady;
            this.plan=plan;
            this.source=source;
            Title=PlaybackTitle(plan.Window);
            Width=plan.Window is { Kind:0,Width:>0 } p?Math.Clamp(p.Width,480,1400):760;
            Height=plan.Window is { Kind:0,Height:>0 } q?Math.Clamp(q.Height+140,320,950):
                source.ContentType.StartsWith("audio/",StringComparison.Ordinal)?360:560;
            MinWidth=380;
            MinHeight=280;
            ShowInTaskbar=false;
            WindowStartupLocation=WindowStartupLocation.CenterOwner;
            var grid=new Grid { RowDefinitions=new("*,Auto") };
            grid.Children.Add(browser);
            var actions=new DockPanel { Margin=new Thickness(8) };
            var close=new Button { Content="Schließen" };
            close.Click+=(_,_)=>Close();
            var full=new Button { Content="Vollbild",Margin=new Thickness(4,0) };
            void Toggle()
            {
                bool enter=WindowState!=WindowState.FullScreen;
                WindowState=enter?WindowState.FullScreen:WindowState.Normal;
                full.Content=enter?"Fenster":"Vollbild";
            }
            full.Click+=(_,_)=>Toggle();
            var size=new MenuItem { Header="Vollbild umschalten" };
            size.Click+=(_,_)=>Toggle();
            var exit=new MenuItem { Header="Schließen" };
            exit.Click+=(_,_)=>Close();
            browser.ContextMenu=new ContextMenu { ItemsSource=new[] { size,exit } };
            KeyDown+=(_,e)=>
            {
                if (e.Key==Key.Escape)
                {
                    if (WindowState==WindowState.FullScreen) Toggle(); else Close();
                }
            };
            DockPanel.SetDock(close,Dock.Right);
            DockPanel.SetDock(full,Dock.Right);
            actions.Children.Add(close);
            actions.Children.Add(full);
            var identity=new TextBlock { Text="PDF · Medium",FontWeight=FontWeight.SemiBold,
                VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(0,0,10,0) };
            DockPanel.SetDock(identity,Dock.Left);
            actions.Children.Add(identity);
            actions.Children.Add(status);
            Grid.SetRow(actions,1);
            grid.Children.Add(actions);
            Content=grid;
            status.Text="Lokales Medium wird geladen …";
            browser.EnvironmentRequested+=(_,e)=>
            {
                e.EnableDevTools=false;
                if (e is WindowsWebView2EnvironmentRequestedEventArgs edge)
                    edge.UserDataFolder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "FreeSlate","Viewer","LocalMedia");
            };
            browser.NewWindowRequested+=(_,e)=>e.Handled=true;
            browser.NavigationStarted+=(_,e)=>
            {
                if (!initial || e.Request is { } u && u.Scheme is not ("about" or "data")) e.Cancel=true;
                else initial=false;
            };
            browser.NavigationCompleted+=async (_,e)=>
            {
                if (closed || loaded) return;
                loaded=true;
                initial=false;
                if (!e.IsSuccess) { status.Text="Der lokale Player ist nicht verfügbar."; return; }
                try
                {
                    const int chunk=192*1024;
                    async Task Send(ReadOnlyMemory<byte> bytes)
                    {
                        for (int i=0;i<bytes.Length && !closed;i+=chunk)
                        {
                            string part=Convert.ToBase64String(bytes.Span.Slice(i,Math.Min(chunk,bytes.Length-i)));
                            await browser.InvokeScript("localPlayer.append('"+part+"')");
                        }
                    }
                    if (layers!=null)
                    {
                        if (layers.PassContextClick) await browser.InvokeScript("localPlayer.playerContext()");
                        if (layers.Page!=null && layers.Bounds is { } box)
                        {
                            await Send(layers.Page);
                            var dimensions=new[]{layers.Width,layers.Height,box.Left,box.Top,box.Width,box.Height};
                            if (!closed) await browser.InvokeScript("localPlayer.layer("+JsonSerializer.Serialize(dimensions)+")");
                        }
                        if (layers.Snapshot!=null && !closed)
                        {
                            await Send(layers.Snapshot);
                            if (!closed) await browser.InvokeScript("localPlayer.layer(null)");
                        }
                    }
                    await Send(source.Bytes);
                    if (!closed) await browser.InvokeScript("localPlayer.load("+JsonSerializer.Serialize(source.ContentType)+")");
                }
                catch (Exception ex) { Failed(ex); }
            };
            browser.WebMessageReceived+=(_,e)=>Dispatcher.UIThread.Post(()=>Ready(e.Body));
            Opened+=(_,_)=>
            {
                try
                {
                    if (fullScreen && WindowState!=WindowState.FullScreen) Toggle();
                    var html=Resource("pdf-media.html").Replace("__nonce__",RandomNumberGenerator.GetHexString(32));
                    browser.NavigateToString(html);
                }
                catch (Exception ex) { Failed(ex); }
            };
            Closing+=(_,_)=>Dispose();
        }

        Action<string>? movieEvent;

        internal Task ShowMovie(Window owner,CancellationToken lifetime,CancellationToken token)
        {
            var completion=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            bool retained=false;
            void Release()
            {
                if (retained) { retained=false; owner.IsEnabled=true; }
                completion.TrySetResult();
            }
            movieEvent=state=>
            {
                if (state=="playing")
                {
                    if (plan.Synchronous && owner.IsEnabled)
                    {
                        owner.IsEnabled=false;
                        retained=true;
                    }
                    return;
                }
                Release();
                if (state=="ended" && plan.Mode=="Once") Close();
            };
            void Dismiss() => Dispatcher.UIThread.Post(()=>{ if (!closed) Close(); });
            var stop=lifetime.Register(Dismiss);
            var cancel=token.Register(Dismiss);
            void Finish()
            {
                movieEvent=null;
                stop.Dispose();
                cancel.Dispose();
                Release();
                Dispose();
            }
            Closed+=(_,_)=>Finish();
            try { Show(owner); }
            catch { Finish(); throw; }
            return plan.Synchronous ? completion.Task : Task.CompletedTask;
        }

        void Failed(Exception error)
        {
            if (!closed) status.Text="Wiedergabe nicht verfügbar. "+error.Message;
        }

        async void Ready(string? message)
        {
            if (closed || message==null) return;
            if (message=="context")
            {
                browser.ContextMenu?.Open(browser);
                return;
            }
            if (message=="error")
            {
                movieEvent?.Invoke("error");
                status.Text="Format oder Gerät wird nicht unterstützt.";
                return;
            }
            if (configured && message is "playing" or "stopped" or "ended")
            {
                movieEvent?.Invoke(message);
                return;
            }
            if (configured || !message.StartsWith("duration:",StringComparison.Ordinal)) return;
            try
            {
                var info=source.Timing;
                if (message!="duration:still")
                {
                    if (!double.TryParse(message.AsSpan(9),NumberStyles.Float,CultureInfo.InvariantCulture,out double seconds) ||
                        !double.IsFinite(seconds) || seconds<=0) return;
                    info=info==null ? new(seconds) : info.Duration==null ? info with { Duration=seconds } : info;
                }
                if (info==null) return;
                var clock=plan.Resolve(info);
                configured=true;
                await browser.InvokeScript("localPlayer.configure("+PlayerParameters(clock)+")");
                // Only a separate, explicit user confirmation requests this.
                // Keep the controls available when the platform blocks playback.
                if (playOnReady && !closed && plan.Rate!=0 && clock.ActiveDuration!=0 &&
                    !source.ContentType.StartsWith("image/",StringComparison.Ordinal))
                    await browser.InvokeScript("void localPlayer.play()");
                if (!closed)
                    status.Text=plan.Alternative is { Length:>0 } description ? description :
                        $"{source.ContentType}  ·  {source.Bytes.Length:N0} Bytes  ·  Nur lokal";
            }
            catch (Exception ex) { Failed(ex); }
        }

        public void Dispose()
        {
            if (closed) return;
            closed=true;
            // The native control owns its lifetime in the visual tree.
            // Stop the audio graph on close as well as on pagehide.
            if (loaded) _=StopAsync();
        }

        async Task StopAsync()
        {
            try { await browser.InvokeScript("window.localPlayer?.close()"); }
            catch (Exception) when (closed) { /* platform has already detached */ }
        }
    }

    internal static string PlayerParameters(PdfMediaTimeline clock)
    {
        var p=clock.Plan;
        return JsonSerializer.Serialize(new
        {
            begin=clock.Begin,end=clock.End,simple=clock.SimpleDuration,active=clock.ActiveDuration,
            repeats=p.Repeats,rate=p.Rate,volume=p.Volume,fit=p.Fit,rotation=p.Rotation,alternate=p.Mode=="Palindrome",
            events=true,
            background=p.Window.Background.Select(x=>(int)Math.Round(255*Math.Clamp(x,0,1))),opacity=p.Window.Opacity
        });
    }
}
