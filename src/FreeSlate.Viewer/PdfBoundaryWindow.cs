using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using FreeSlate.Skia;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    // This preview has its own rendering document. No edits to boxes or
    // print settings enter the current view, source file or export.
    async Task ShowPdfBoundaries(Window owner,View shown,PdfDocument doc)
    {
        var visible=await VisiblePdfPages(doc.PageCount);
        if (!owner.IsVisible || view!=shown) return;
        var changes=new PdfChanges(doc.CaptureLayerState(),doc.CaptureFormEdits(),PdfZoom,
            doc.CaptureActionState(),Digest:doc.SourceSha256);
        bool proof=doc.AccessRights.CanPrintHighQuality && doc.AccessRights.CanCopy;
        var popup=new Window
        {
            Title="Seitenrahmen und Farbauszüge",Width=835,Height=690,MinWidth=520,MinHeight=450,
            WindowStartupLocation=WindowStartupLocation.CenterOwner,ShowInTaskbar=false
        };
        var first=Math.Clamp(visible.FirstOrDefault(),1,doc.PageCount);
        var page=new NumericUpDown
        {
            Name="PdfBoundaryPage",Minimum=1,Maximum=doc.PageCount,Increment=1,Value=first,
            Width=110,FormatString="0",ClipValueToMinMax=true
        };
        AutomationProperties.SetName(page,"Seite");
        var mode=new ComboBox
        {
            Name="PdfBoundaryMode",ItemsSource=proof ? new[]{"Seitenrahmen","Druckvorschau"} :
                new[]{"Seitenrahmen"},SelectedIndex=0,MinWidth=170
        };
        AutomationProperties.SetName(mode,"Vorschau");
        var top=new WrapPanel();
        top.Children.Add(new TextBlock { Text="Seite",VerticalAlignment=VerticalAlignment.Center,Margin=new(0,0,9,0) });
        top.Children.Add(page);
        top.Children.Add(new TextBlock
        {
            Text=$"von {doc.PageCount}",VerticalAlignment=VerticalAlignment.Center,Margin=new(8,0,18,0)
        });
        top.Children.Add(mode);
        var scan=new CheckBox
        {
            Name="PdfDevicePixels",Content="Flächen bis zum Pixelrand füllen",
            IsVisible=false,Margin=new(16,0,0,0)
        };
        ToolTip.SetTip(scan,"Füllt auch teilweise getroffene Pixel. Bilder werden an der Pixelmitte abgetastet.");
        top.Children.Add(scan);

        var selection=new ComboBox
        {
            Name="PdfHalftoneSelection",ItemsSource=new[]{"Klassisch","Objektbezogen"},
            SelectedIndex=0,MinWidth=160,Margin=new(0,0,14,0)
        };
        AutomationProperties.SetName(selection,"Rasterverfahren");
        ToolTip.SetTip(selection,"Klassisch verwendet bei Transparenz die Gerätevorgabe. "+
            "Objektbezogen übernimmt das Raster des letzten sichtbaren Objekts je Druckfarbe.");
        var dots=new CheckBox { Name="PdfHalftoneDots",Content="Rasterpunkte anzeigen" };
        var levels=new NumericUpDown
        {
            Name="PdfHalftoneLevels",Minimum=2,Maximum=256,Increment=1,Value=2,
            Width=110,FormatString="0",ClipValueToMinMax=true,IsEnabled=false
        };
        AutomationProperties.SetName(levels,"Stufen je Druckfarbe");
        ToolTip.SetTip(levels,"Zwei Stufen bedeuten Papier oder volle Deckung. Mehr Stufen erlauben Zwischentöne.");
        var shades=new StackPanel { Orientation=Orientation.Horizontal,Margin=new(14,0,0,0) };
        shades.Children.Add(new TextBlock
        {
            Text="Stufen je Farbe",VerticalAlignment=VerticalAlignment.Center,Margin=new(0,0,8,0)
        });
        shades.Children.Add(levels);
        var settings=new WrapPanel { Margin=new(0,6,0,0),IsVisible=false };
        settings.Children.Add(new TextBlock
        {
            Text="Rasterverfahren",VerticalAlignment=VerticalAlignment.Center,Margin=new(0,0,9,0)
        });
        settings.Children.Add(selection);
        settings.Children.Add(dots);
        settings.Children.Add(shades);

        var kinds=new[]{PdfPageBox.CropBox,PdfPageBox.BleedBox,PdfPageBox.TrimBox,PdfPageBox.ArtBox};
        string[] labels=["Ausschnitt","Anschnitt","Endformat","Objektrahmen"];
        uint[] colors=[0x006AD4,0xCC3055,0x008164,0x8B47BE];
        var defaults=kinds.Select((kind,i)=>(kind,style:new PdfBoxStyle(colors[i])))
            .ToDictionary(item=>item.kind,item=>item.style);
        var options=new WrapPanel { Margin=new(0,6,0,0) };
        var toggles=new CheckBox[kinds.Length];
        var samples=new Border[kinds.Length];
        var message=new TextBlock { Name="PdfBoundarySummary",TextWrapping=TextWrapping.Wrap,Margin=new(0,4,0,8) };
        var image=new Image { Name="PdfBoundaryImage",Stretch=Stretch.Uniform,Margin=new(12) };
        AutomationProperties.SetName(image,"Vorschau der ausgewählten Seite");
        var close=new Button { Name="PdfBoundaryClose",Content="Schließen",HorizontalAlignment=HorizontalAlignment.Right };
        close.Click+=(_,_)=>popup.Close();
        var foot=new DockPanel { Margin=new(0,10,0,0) };
        DockPanel.SetDock(close,Dock.Right);
        foot.Children.Add(close);
        foot.Children.Add(new TextBlock
        {
            Text=proof ? "Hilfslinien erscheinen nur in der Rahmenansicht. Die Druckvorschau zeigt den Anschnitt." :
                "Hilfslinien erscheinen nur in der Rahmenansicht.",
            Margin=new(0,0,15,0),TextWrapping=TextWrapping.Wrap,VerticalAlignment=VerticalAlignment.Center
        });
        var content=new DockPanel { Margin=new(16) };
        DockPanel.SetDock(foot,Dock.Bottom);
        content.Children.Add(foot);
        foreach (Control row in new Control[]{top,options,settings,message})
        {
            DockPanel.SetDock(row,Dock.Top);
            content.Children.Add(row);
        }
        content.Children.Add(new Border { Background=new SolidColorBrush(Color.FromRgb(98,102,108)),Child=image });
        popup.Content=content;
        using var lifetime=new CancellationTokenSource();
        var cancel=lifetime.Token;
        Bitmap? bitmap=null;
        int request=0;
        var gate=new SemaphoreSlim(1);
        async Task Preview()
        {
            if (page.Value is not decimal selected || selected!=decimal.Truncate(selected) ||
                selected<1 || selected>doc.PageCount || cancel.IsCancellationRequested) return;
            int number=(int)selected;
            int id=++request;
            bool print=mode.SelectedIndex==1;
            var show=kinds.Where((_,i)=>toggles[i].IsChecked==true).ToHashSet();
            bool objectBased=selection.SelectedIndex==1, screened=dots.IsChecked==true;
            bool devicePixels=scan.IsChecked==true;
            var count=levels.Value;
            levels.IsEnabled=screened;
            scan.IsVisible=print;
            options.IsVisible=!print;
            settings.IsVisible=print;
            message.Text="Vorschau wird erstellt…";
            image.Source=null;
            bitmap?.Dispose();
            bitmap=null;
            if (print && screened && (count is not decimal k || k!=decimal.Truncate(k) || k is < 2 or > 256))
            {
                message.Text="Bitte eine ganze Zahl zwischen 2 und 256 für die Farbstufen eingeben.";
                return;
            }
            int? screenLevels=print && screened ? (int)count!.Value : null;
            try
            {
                await gate.WaitAsync(cancel);
                try
                {
                    if (cancel.IsCancellationRequested || id!=request) return;
                    using var original=doc.OpenSourceStream();
                    var result=await Task.Run(()=>
                    {
                        using var preview=PdfDocument.Open(original,shown.Password);
                        changes.Apply(preview);
                        var bounds=preview.PageBoundaries(number,defaults);
                        byte[] bytes;
                        string text;
                        if (print)
                        {
                            var (w,h)=preview.Size(number,PdfPageBox.BleedBox);
                            int dpi=(int)Math.Clamp(Math.Floor(Math.Min(118000/w,108000/h)),1,144);
                            var plates=preview.SimulateSeparations(number,new PdfPlateOptions
                            {
                                Box=PdfPageBox.BleedBox,Dpi=dpi,ScreenLevels=screenLevels,ScanConversion=devicePixels,
                                HalftoneSelection=objectBased ? PdfHalftoneSelection.ObjectBased : PdfHalftoneSelection.Classic
                            },cancellationToken:cancel);
                            bytes=plates.Png();
                            var inks=plates.Colorants.Select(PdfNameText.Display).Select(name=>
                                name.Length>88 ? name[..(char.IsHighSurrogate(name[87]) ? 87 : 88)]+"…" : name);
                            string policy=objectBased ? "objektbezogen" : "klassisch";
                            string output=plates.ScreenLevels switch
                            {
                                null => "Tonwerte", 2 => "Rasterpunkte", int n => $"{n} Stufen je Farbe"
                            };
                            text=$"{dpi} dpi   ·   {output}, {policy}   ·   "+string.Join("   ·   ",inks);
                            if (devicePixels) text+="   ·   Ganze Pixel";
                            if (plates.Limitations.Count!=0) text+="   ·   Näherungswerte für nicht definierte Druckfarben";
                        }
                        else
                        {
                            var frame=preview.DisplayBoundaryPreview(number,show,defaults);
                            bytes=MediaBitmap(frame.Scene,1640,1500);
                            var unit=preview.PageInfo(number).UserUnit;
                            var details=bounds.Where(e=>e.Style!=null && e.Bounds!=null && show.Contains(e.Box)).Select(e=>
                            {
                                var b=e.Bounds!.Value;
                                return $"{labels[Array.IndexOf(kinds,e.Box)]} {(b.Right-b.Left)*unit:0.##} × {(b.Top-b.Bottom)*unit:0.##} pt";
                            });
                            text=string.Join("   ·   ",details);
                            if (text=="") text=$"Papierformat {frame.Scene.Width:0.##} × {frame.Scene.Height:0.##} pt";
                        }
                        return (bounds,bytes,text);
                    },cancel);
                    if (id!=request || cancel.IsCancellationRequested) return;
                    for (int i=0;i<kinds.Length;i++)
                    {
                        var boundary=result.bounds.Single(b=>b.Box==kinds[i]);
                        toggles[i].IsEnabled=boundary is { Bounds:not null,Style:not null };
                        samples[i].Background=boundary.Style is { } style ?
                            new SolidColorBrush(Color.FromUInt32(0xff000000|style.Rgb)) : Brushes.Transparent;
                    }
                    using var stream=new MemoryStream(result.bytes,false);
                    bitmap=new Bitmap(stream);
                    image.Source=bitmap;
                    message.Text=result.text;
                }
                finally { gate.Release(); }
            }
            catch (OperationCanceledException) when (cancel.IsCancellationRequested) { }
            catch (Exception ex)
            {
                if (id==request && !cancel.IsCancellationRequested)
                    message.Text="Vorschau nicht verfügbar. "+ex.Message;
            }
        }
        for (int i=0;i<kinds.Length;i++)
        {
            var sample=samples[i]=new Border { Width=16,Height=4,Margin=new(2,0,6,0) };
            var label=new StackPanel { Orientation=Orientation.Horizontal };
            label.Children.Add(sample);
            label.Children.Add(new TextBlock { Text=labels[i] });
            var toggle=toggles[i]=new CheckBox
                { Content=label,Name="PdfGuide"+kinds[i],IsChecked=true,Margin=new(0,0,15,0) };
            AutomationProperties.SetName(toggle,labels[i]);
            toggle.IsCheckedChanged+=async (_,_)=>await Preview();
            options.Children.Add(toggle);
        }
        selection.SelectionChanged+=async (_,_)=>await Preview();
        dots.IsCheckedChanged+=async (_,_)=>await Preview();
        levels.ValueChanged+=async (_,_)=>await Preview();
        scan.IsCheckedChanged+=async (_,_)=>await Preview();
        mode.SelectionChanged+=async (_,_)=>await Preview();
        page.ValueChanged+=async (_,_)=>await Preview();
        popup.Opened+=async (_,_)=>await Preview();
        popup.Closed+=(_,_)=> { lifetime.Cancel(); image.Source=null; bitmap?.Dispose(); };
        await popup.ShowDialog(owner);
    }
}
