using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckPortfolio(MainWindow app,string folder)
    {
        var input = Path.Combine(folder,"collection.pdf");
        byte[] source = File.ReadAllBytes(input);
        async Task<PdfPortfolioWindow> Opened(Window owner)
        {
            await Wait(() => owner.OwnedWindows.Any(w => w is PdfPortfolioWindow));
            var top = owner.OwnedWindows.OfType<PdfPortfolioWindow>().Single();
            await Task.Delay(60);
            await Wait(() => !top.Working);
            return top;
        }
        await app.LoadAsync(input);
        var win = await Opened(app);
        T Get<T>(string name) where T: Control => win.GetVisualDescendants().OfType<T>().Single(x=>x.Name=="Portfolio"+name);
        Button Button(string name) => Get<Button>(name);
        async Task Set(Action action)
        {
            action();
            await Task.Delay(70);
            await Wait(() => !win.Working);
        }
        async Task Hit(string name) => await Set(() => Click(Button(name)));
        var layout = Get<ComboBox>("Layout");
        var split = Get<ComboBox>("Split");
        Check(layout.SelectedIndex==5 && split.SelectedIndex==1,"Choose Tree after an unknown navigator layout");
        Check(Get<Image>("Image").Source!=null && Get<TextBlock>("Caption").Text!.Contains("letter.pdf"),
            "Preview the selected embedded PDF in its folder");
        Check(Button("Open").IsVisible && !Button("Save").IsEnabled, "Nested preview leaves parent unchanged");
        Click(Button("Open"));
        var child = await Opened(win);
        Check(child.GetVisualDescendants().OfType<ComboBox>().Single(x=>x.Name=="PortfolioLayout").SelectedIndex==1,
            "Nested PDF 1.7 collection uses tile mode");
        child.Close();
        await Wait(() => !win.Working);
        await Hit("Up");
        Check(Button("Folder3").IsVisible && Button("Item1").IsVisible && !Button("Up").IsEnabled,
            "Tree includes child folders and file leaves");
        await Hit("Folder7");
        Check(Get<TextBlock>("Path").Text!.Contains("Notes"),"Browse a child folder");
        await Hit("Up");
        foreach (int i in new[]{0,1,2,3,4,5,6})
        {
            await Set(() => layout.SelectedIndex=i);
            var contents = Get<ScrollViewer>("Entries").Content;
            Check(i switch
            {
                1 => contents is WrapPanel,
                2 => contents is StackPanel { Orientation:Avalonia.Layout.Orientation.Horizontal },
                3 => contents is Canvas,
                6 => Button("Reveal").IsVisible,
                _ => contents is StackPanel
            },"Portfolio layout " + i);
        }
        await Hit("Reveal");
        Check(layout.SelectedIndex==0,"Explicitly show a hidden collection");
        await Set(() => Get<ComboBox>("Sort").SelectedIndex = 1);
        await Hit("Direction");
        Check(!Button("Save").IsEnabled,"Browse and sort without changing the saved order");
        await Hit("Folder3");
        await Hit("Item0");
        var edit = Get<Expander>("Edit");
        await Set(() => edit.IsExpanded=true);
        var fields=Get<ComboBox>("Field");
        await Set(() => fields.SelectedIndex = 2);
        var value=Get<TextBox>("Data");
        Check(value.Text=="10" && fields.ItemCount==7,"Only editable cells are offered");
        value.Text="not a number";
        await Hit("Set");
        Check(!Button("Save").IsEnabled && Get<TextBlock>("Status").Text!.Contains("Dezimalpunkt"),
            "Invalid edits do not enable saving");
        value.Text="38.25";
        Get<TextBox>("Prefix").Text="USD ";
        await Hit("Set");
        Check(Button("Save").IsEnabled,"Valid edits enable a new copy");
        Get<TextBox>("Name").Text = "Records";
        await Hit("NewFolder");
        Check(Button("Folder1").IsVisible,"Allocate folder ID from Free");
        var move = Get<ComboBox>("Target");
        move.SelectedIndex = move.Items.Cast<string>().ToList().FindIndex(s=>s.EndsWith("Records"));
        await Hit("Move");
        Check(Get<TextBlock>("Path").Text!.Contains("Records"),"Move a file and follow the selection");
        await Hit("Initial");
        await Hit("KeepOrder");
        await Hit("KeepLayout");
        string path = Path.Combine(folder,"portfolio-" + Guid.NewGuid().ToString("N") + ".pdf");
        await win.WriteCopy(path);
        using (var copy = PdfDocument.Open(path))
        {
            var portfolio = copy.Collection!;
            var item = portfolio.Items.Single(i=>i.Id==portfolio.InitialItemId);
            Check(item.FolderId==1 && item.Values["cost"].Display=="USD 38.25",
                "Verify typed subitem and selected member after reopening the saved PDF");
            Check(portfolio.Layout=="D" && portfolio.Sort.Count==1 && portfolio.Sort[0].Key=="file",
                "Persist an explicit presentation choice");
            using var nested = copy.OpenCollectionItem(item.Id);
            Check(nested.Collection?.View=="T","Nested PDF survives the viewer save");
        }
        try { await win.WriteCopy(path); throw new Exception("overwrote a portfolio"); }
        catch (IOException) { Check(File.ReadAllBytes(input).AsSpan().SequenceEqual(source), "No overwrite or source change"); }
        await Hit("Close");
        await app.LoadAsync(Path.Combine(folder,"collection-hidden.pdf"));
        await Task.Delay(180);
        Check(!app.OwnedWindows.Any(),"Hidden portfolio with no default item shows only the containing document");
        var options=await Open(app,"Dokument");
        Click(options.GetVisualDescendants().OfType<Button>().Single(b=>b.Name=="PdfPortfolio"));
        win=await Opened(app);
        Check(Get<ComboBox>("Layout").SelectedIndex==0,"Open the initially hidden collection from document options");
        win.Close();
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await app.LoadAsync(Path.Combine(folder,"collection-initial.pdf"));
        win=await Opened(app);
        Check(Button("Reveal").IsVisible && Get<Image>("Image").Source!=null,
            "Show the selected PDF while navigation starts hidden");
        Click(Button("Reveal"));
        win.Close();
        await Wait(()=>!win.Working);
        Check(app.IsVisible,"A closed preview cannot replace the main viewer");
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await app.LoadAsync(Path.Combine(folder,"collection-deep.pdf"));
        win=await Opened(app);
        Check(Button("Next").IsEnabled && Button("Folder1").IsVisible,"Start at the collection root");
        await Hit("Next");
        Check(!Button("Next").IsEnabled && Button("Folder125").IsVisible && Button("Item0").IsVisible,
            "The second page of the tree includes the deepest file");
        await Hit("Folder125");
        Check(Get<TextBlock>("Path").Text!.EndsWith("group-125",StringComparison.Ordinal) && Button("Item0").IsVisible,
            "A compact breadcrumb preserves the selected deep folder");
        await Hit("Up");
        Check(Button("Folder125").IsVisible,"Keep the tree usable after returning to the deep parent");
        await Hit("Close");
    }
}
