using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckModelMarkup(PdfModelWindow player,string folder)
    {
        static T Item<T>(Window w,string name) where T:Control =>
            w.GetVisualDescendants().OfType<T>().Single(x=>x.Name==name);
        static async Task Save(PdfModelMarkupWindow dialog,string? destination)
        {
            dialog.SelectCopyPath=()=>Task.FromResult(destination);
            var button=Item<Button>(dialog,"PdfMarkupSave");
            Click(button);
            await Wait(()=>button.IsEnabled);
            if (destination!=null && !File.Exists(destination))
                throw new InvalidDataException(Item<TextBlock>(dialog,"PdfMarkupNotice").Text);
        }
        var original=Path.Combine(folder,"model.pdf");
        byte[] source=File.ReadAllBytes(original);
        string NewPath()=>Path.Combine(folder,"markup-"+Guid.NewGuid().ToString("N")+".pdf");
        string added=NewPath(), projected=NewPath(), changed=NewPath(), deleted=NewPath();
        var open=Item<Button>(player,"PdfModelMarkup");
        Check(open.IsVisible && open.IsEffectivelyEnabled,"A stored 3D view offers comment editing");
        Click(open);
        await Wait(()=>player.OwnedWindows.Count!=0 || open.IsEffectivelyEnabled);
        var dialog=(PdfModelMarkupWindow)player.OwnedWindows.Single();
        await Task.Delay(35);
        var author=Item<TextBox>(dialog,"PdfMarkupAuthor");
        var message=Item<TextBox>(dialog,"PdfMarkupMessage");
        var notice=Item<TextBlock>(dialog,"PdfMarkupNotice");
        await Save(dialog,null);
        Check(notice.Text?.Contains("Namen")==true,"The editor requires a name and a comment");
        author.Text="Tester";
        message.Text="Model note";
        await Save(dialog,null);
        Check(notice.Text=="" && dialog.IsVisible,"A cancelled picker leaves the note available");
        await Save(dialog,original);
        Check(notice.Text?.Contains("neuen Dateinamen")==true && source.SequenceEqual(File.ReadAllBytes(original)),
            "A markup copy cannot replace the original");
        await Save(dialog,added);
        using (var read=PdfDocument.Open(added))
        {
            var art=read.Artwork(0);
            var item=read.ArtworkMarkups(0,art.Views[0]).Single();
            Check(item.Author=="Tester" && item.Contents=="Model note" && item.Kind==PdfArtworkMarkupKind.Text &&
                read.ArtworkMarkups(0,art.Views[1]).Count==0,"A saved desktop note belongs to one camera");
        }
        var kind=Item<ComboBox>(dialog,"PdfMarkupKinds");
        kind.SelectedIndex=4;
        var anchor=Item<TextBox>(dialog,"PdfMarkupAnchor");
        Check(Item<StackPanel>(dialog,"PdfMarkupProjection").IsVisible && !string.IsNullOrEmpty(anchor.Text),
            "Projection editing offers an initial world point");
        anchor.Text="0 x 3";
        await Save(dialog,null);
        Check(notice.Text?.Contains("Koordinate")==true,"Reject a malformed world point before choosing a file");
        anchor.Text="0 0 3";
        Item<TextBox>(dialog,"PdfMarkupLabel").Text="1,5 1 3";
        Item<TextBox>(dialog,"PdfMarkupTitle").Text="Label";
        await Save(dialog,projected);
        dialog.Close();
        await Wait(()=>open.IsEffectivelyEnabled && player.OwnedWindows.Count==0);
        using (var read=PdfDocument.Open(projected))
        {
            var item=read.ArtworkMarkups(0,read.Artwork(0).Views[0]).Single();
            Check(item.Anchor?.TextPosition==new PdfPoint3(1.5,1,3) && item.Anchor.Title=="Label" &&
                item.Rectangle==default && item.Kind==PdfArtworkMarkupKind.Projection,
                "The copied 3D note stores world coordinates and a name without an extra page icon");
        }
        async Task Edit(string file,string target,bool remove)
        {
            using var read=PdfDocument.Open(file);
            using var scene=read.OpenArtwork(0);
            scene.Activate();
            var items=read.ArtworkMarkups(0,scene.Current!);
            var editor=new PdfModelMarkupWindow(read,scene,null,items,new(default,default),CancellationToken.None);
            var active=editor.ShowDialog(player);
            await Task.Delay(35);
            Item<ComboBox>(editor,"PdfMarkupEntries").SelectedIndex=1;
            var text=Item<TextBox>(editor,"PdfMarkupMessage");
            Check(text.Text==(remove ? "New text" : "Model note"),"Load the existing view comment");
            if (remove) Item<CheckBox>(editor,"PdfMarkupDelete").IsChecked=true;
            else text.Text="New text";
            await Save(editor,target);
            editor.Close();
            await active;
            await editor.Finish();
        }
        await Edit(projected,changed,false);
        await Edit(changed,deleted,true);
        using var last=PdfDocument.Open(deleted);
        Check(last.ArtworkMarkups(0,last.Artwork(0).Views[0]).Count==0 &&
            last.Artwork(0).Views[0].Measurements.Count==1 && File.ReadAllBytes(deleted).AsSpan().StartsWith(File.ReadAllBytes(changed)) &&
            source.SequenceEqual(File.ReadAllBytes(original)),
            "Removing a projected note keeps the original measurement and the entire revision history");
    }
}
