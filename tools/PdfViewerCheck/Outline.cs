using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.VisualTree;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckOutline(MainWindow app,string folder)
    {
        string path=Path.Combine(folder,"outline.pdf");
        var before=File.ReadAllBytes(path);
        await app.LoadAsync(path);
        var dialog=await Open(app,"Lesezeichen");
        var view=dialog.GetVisualDescendants().OfType<ListBox>().Single(x=>x.Name=="PdfOutline");
        Button Action(string name)=>dialog.GetVisualDescendants().OfType<Button>().Single(x=>x.Name=="PdfOutline"+name);
        async Task Keypress(PhysicalKey key)
        {
            await Task.Delay(50);
            if (!view.Focus()) throw new InvalidDataException("Cannot focus the outline");
            dialog.KeyPressQwerty(key,RawInputModifiers.None);
            dialog.KeyReleaseQwerty(key,RawInputModifiers.None);
            await Task.Delay(50);
        }
        view.SelectedIndex=0;
        Check(view.ItemCount==5 && !Action("Jump").IsEnabled && Action("Toggle").IsEnabled,
            "Show a heading without a destination and honour the closed child branch");
        var styled=view.GetVisualDescendants().OfType<TextBlock>().Single(x=>x.Text=="Details");
        Check(styled.FontWeight==FontWeight.Bold && styled.FontStyle==FontStyle.Italic &&
            styled.Foreground is ISolidColorBrush brush && brush.Color==Color.FromRgb(51,102,153),
            "Use the outline entry's bold, italic and RGB attributes");
        Click(Action("Branch0"));
        Check(view.ItemCount==2 && view.SelectedIndex==0,"Collapse all descendants of one heading");
        Click(Action("Toggle"));
        Check(view.ItemCount==5,"Reopen the heading without expanding its closed child");
        view.SelectedIndex=2;
        await Keypress(PhysicalKey.ArrowRight);
        Check(view.ItemCount==6 && view.SelectedIndex==2,$"Expand a child with the right arrow ({view.ItemCount} visible, selected {view.SelectedIndex})");
        await Keypress(PhysicalKey.ArrowRight);
        Check(view.SelectedIndex==3 && !Action("Toggle").IsEnabled,"Right arrow reaches the first child");
        await Keypress(PhysicalKey.ArrowLeft);
        Check(view.SelectedIndex==2,"Left arrow reaches the parent outline item");
        view.SelectedIndex=3;
        Click(Action("Jump"));
        await Wait(()=>app.OwnedWindows.Count==0 && Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(Find<TextBox>(app,"PageBox").Text=="2" && File.ReadAllBytes(path).SequenceEqual(before),
            "Follow a previously hidden outline target without changing the PDF");
    }
}
