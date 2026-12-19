using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckPrintFields(MainWindow app,string folder)
    {
        await app.LoadAsync(Path.Combine(folder,"print-fields.pdf"));
        var dialog = await Open(app,"Druckfelder");
        var list = dialog.GetVisualDescendants().OfType<ListBox>().Single(x=>x.Name=="PdfPrintFields");
        await Wait(()=>list.ItemCount == 3);
        Check(list.Items.Cast<string>().SequenceEqual(new[]
        {
            "Receive news · Kontrollkästchen · Ausgewählt",
            "City · Textfeld · North",
            "Second · Optionsfeld · Nicht ausgewählt"
        }),"Read graphical states and the textual value in structure order");
        var tabs = dialog.GetVisualDescendants().OfType<TabControl>().Single();
        Check(tabs.Items.Cast<TabItem>().All(t=>t.Header?.ToString()!="Formular") &&
            !list.GetVisualDescendants().Any(x=>x is TextBox or CheckBox or RadioButton or ComboBox),
            "Keep printed page controls read only");
        var page = dialog.GetVisualDescendants().OfType<ComboBox>().Single(x=>x.Name=="PdfPrintPage");
        Check(page.SelectedItem?.ToString()=="Seite 1","Select the printed page containing the form");
        Click(dialog.GetVisualDescendants().OfType<Button>().Single(x=>x.Name=="PdfShowPrintPage"));
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(app.OwnedWindows.Count==0 && Find<TextBox>(app,"PageBox").Text=="1","Follow a printed field back to its page");
    }
}
