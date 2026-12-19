using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckMedia(MainWindow app,string folder)
    {
        foreach (string file in new[]{"model","model-prc","instances"})
        {
            await app.LoadAsync(Path.Combine(folder,file+".pdf"));
            await Task.Delay(150);
            var browser=await Open(app,"Medien");
            var list=browser.GetVisualDescendants().ToList();
            var choose=list.OfType<ComboBox>().Single(c=>c.Name=="PdfMediaConfigurations");
            var media=list.OfType<ComboBox>().Single(c=>c.Name=="PdfMedia");
            var show=list.OfType<Button>().Single(c=>c.Name=="PdfPlayMedia");
            Check(show.IsVisible && show.IsEnabled && browser.OwnedWindows.Count==0,file+" is inactive until requested");
            if (file=="instances")
            {
                Check(choose.IsVisible && choose.ItemCount==2,"Both configurations address the same embedded asset");
                media.SelectedIndex=2;
                Check(!show.IsVisible,"A script resource cannot be played");
                media.SelectedIndex=0;
                choose.SelectedIndex=1;
            }
            if (file=="model") await CheckMediaConsent(browser);
            Click(show);
            await Wait(()=>browser.OwnedWindows.Count!=0 || show.IsEffectivelyEnabled);
            if (browser.OwnedWindows.Count==0)
                throw new InvalidOperationException(string.Join(" ",list.OfType<TextBlock>().Select(t=>t.Text)));
            var player=(PdfModelWindow)browser.OwnedWindows.Single();
            T Get<T>(string name) where T:Control => player.GetVisualDescendants().OfType<T>().Single(c=>c.Name==name);
            var image=Get<Image>("PdfModelImage");
            var state=Get<TextBlock>("PdfModelStatus");
            var view=Get<ComboBox>("PdfModelViews");
            var larger=Get<Button>("PdfModelLarger");
            await Wait(()=>larger.IsEffectivelyEnabled);
            Check(image.Source!=null,file+" local 3D image. "+state.Text);
            async Task Frame(Action select,string message)
            {
                var old=image.Source;
                select();
                await Wait(()=>larger.IsEffectivelyEnabled);
                Check(image.Source!=old,message+" "+state.Text);
            }
            if (file=="model")
            {
                var tools=Get<WrapPanel>("PdfModelToolbar");
                var pane=Get<WrapPanel>("PdfModelPane");
                Check(tools.IsVisible && !pane.IsVisible,"A model initially has a toolbar and no navigation pane");
                Click(Get<Button>("PdfModelToolbarToggle"));
                Click(Get<Button>("PdfModelPaneToggle"));
                Check(!tools.IsVisible && pane.IsVisible,"Toolbar and model pane can be changed independently");
                Click(Get<Button>("PdfModelToolbarToggle"));
                var title=Get<TextBox>("PdfModelMeasurementTitle");
                var names=Get<ComboBox>("PdfModelMeasurements");
                Check(names.IsVisible && title.Text=="Spot","Initial 3D measurement name");
                title.Text="Details";
                Click(Get<Button>("PdfModelMeasurementRename"));
                Check(names.SelectedItem is string name && name.StartsWith("Details"),"Name changed locally");
                var context=Get<Button>("PdfModelPage");
                Check(context.IsVisible,"Embedded artwork offers a page context");
                await Frame(()=>Click(context),"Show the model by itself");
                await Frame(()=>Click(context),"Return to the embedded model");
                CheckModelPlacement(browser);
                await CheckModelMarkup(player,folder);
            }
            if (file=="instances")
            {
                Check(!Get<Button>("PdfModelMarkup").IsVisible,"RichMedia does not offer a 3D annotation edit");
                var preview=Get<Button>("PdfModelSnapshot");
                Check(preview.IsVisible && (string?)preview.Content=="Modell","Initial RichMedia view displays its snapshot");
                Check(Get<Border>("PdfModelPlane").ContextMenu!=null,"The default context menu stays in the viewer");
                await Frame(()=>Click(preview),"Resume live artwork");
            }
            await Frame(()=>Click(larger),"Magnify");
            if (file=="model") Check(!Get<Button>("PdfModelMarkup").IsEnabled,"Moving the camera suspends comment editing");
            await Frame(()=>Click(Get<Button>("PdfModelReset")),"Reset");
            if (file=="model") Check(Get<Button>("PdfModelMarkup").IsEnabled,"A reset returns to the stored comment view");
            if (file=="instances")
            {
                Check(Get<Button>("PdfModelSnapshot").IsVisible,"RichMedia snapshot available");
                Check((string?)Get<Button>("PdfModelSnapshot").Content=="Modell","Reset restores the view snapshot");
                await Frame(()=>Click(Get<Button>("PdfModelSnapshot")),"Replace snapshot with the interactive model");
            }
            if (file!="model-prc")
                await Frame(()=>view.SelectedIndex=1,"Change camera");
            if (file=="model-prc")
            {
                var parts=Get<ComboBox>("PdfModelNodes");
                var names=parts.Items.Cast<string>().ToArray();
                Check(names.Contains("Körper (1/2)") && names.Contains("Körper (2/2)"),"Duplicate PRC names stay separate");
                parts.SelectedIndex=Array.IndexOf(names,"Körper (2/2)");
            }
            if (file=="model")
            {
                var title=Get<TextBox>("PdfModelMeasurementTitle");
                Check(!title.IsVisible,"A measurement belongs to the selected view");
                await Frame(()=>view.SelectedIndex=0,"Return to annotated view");
                Check(title.IsVisible && title.Text=="Details","Return to local measurement name");
                await Frame(()=>view.SelectedIndex=1,"Return to second view");
                var animate=Get<Button>("PdfModelPlay");
                Check(animate.IsVisible,"A timed model has play controls");
                await Frame(()=>Click(animate),"Start animation");
                await Task.Delay(105);
                await Frame(()=>Click(animate),"Pause during playback");
                Check((string?)animate.Content=="Animation starten","Pause was applied to the worker");
            }
            await Frame(()=>Click(Get<Button>("PdfModelVisibility")),"Change node visibility");
            Click(larger);
            player.Close();
            await Wait(()=>browser.OwnedWindows.Count==0 && show.IsEffectivelyEnabled);
            Check(show.IsEnabled,"Returning from an in-flight render enables the source list");
            browser.Close();
            await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        }
    }
}
