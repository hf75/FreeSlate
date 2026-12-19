using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckObjectData(MainWindow app,string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"object-data.pdf"));
        var dialog=await Open(app,"Objektdaten");
        var list=dialog.GetVisualDescendants().OfType<ListBox>().Single(x=>x.Name=="PdfObjectProperties");
        await Wait(()=>list.ItemCount==5);
        var visible=list.Items.Cast<string>().ToArray();
        Check(visible.SequenceEqual(new[]{"Part number · 002498","Cost · -3.25","Ready · true",
            "Weight · 12 kg","Code · Other"}),"Use formatted object properties in file order");
        Check(visible.All(x=>!x.Contains("Supplier") && !x.Contains("undisclosed")),
            "Do not present hidden user properties");
        var current=dialog.GetVisualDescendants().OfType<ComboBox>().Single(x=>x.Name=="PdfPropertyOwner");
        Check(current.SelectedItem?.ToString()=="1. Item · Seite 1","Show the owning structure element and its page");
        Click(dialog.GetVisualDescendants().OfType<Button>().Single(x=>x.Name=="PdfPropertyPage"));
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(app.OwnedWindows.Count==0 && Find<TextBox>(app,"PageBox").Text=="1","Follow an object property to its page");
    }
}
