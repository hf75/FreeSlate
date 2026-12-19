using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckFormFiles(MainWindow app,string folder)
    {
        string input = Path.Combine(folder,"field-transfer.pdf");
        await app.LoadAsync(input);
        var dialog = await Open(app,"Formular");
        var pane = dialog.GetVisualDescendants().OfType<Expander>().Single(x=>x.Name=="PdfFormFiles");
        pane.IsExpanded = true;
        var files = (MainWindow.FormDataControls)pane.Content!;
        TextBox Town() => dialog.GetVisualDescendants().OfType<TextBox>().Single(x=>x.Name=="PdfFieldValue");
        Check(Town().Text=="Before","Display the original field before importing form data");
        using (var stream = File.OpenRead(Path.Combine(folder,"field-transfer.fdf"))) files.LoadValues(stream,false);
        await Wait(()=>Town().Text=="Now");
        Check(files.Message.Text?.Contains("Reviewed")==true && !files.Message.Text.Contains("PRIVATE"),
            "Identify and show the supplied PDFDocEncoding status separately from scripts");
        foreach (bool xml in new[]{ false,true })
        {
            string extension = xml ? ".xfdf" : ".fdf";
            bool refused = false;
            using (var stream = File.OpenRead(Path.Combine(folder,"field-rollback"+extension)))
                try { files.LoadValues(stream,xml); }
                catch (InvalidDataException) { refused=true; }
            Check(refused && Town().Text=="Now","Rollback a password write in "+extension);
            string output = Path.Combine(folder,"local-"+Guid.NewGuid().ToString("N")+extension);
            files.SaveValues(output);
            byte[] written = File.ReadAllBytes(output);
            using (var values = new MemoryStream(written))
            {
                if (xml)
                {
                    var fields = System.Xml.Linq.XDocument.Load(values).Descendants().Where(x=>x.Name.LocalName=="field");
                    Check(fields.Single().Attribute("name")?.Value=="town" && fields.Single().Value=="Now",
                        "Omit password, file and NoExport fields from the standalone XFDF");
                }
                else
                {
                    var field = PdfFdfDocument.Open(values).Fields.Single();
                    Check(field.Name=="town" && field.Values?.Single()=="Now",
                        "Omit password, file and NoExport fields from the standalone FDF");
                }
            }
            Town().Text="Intermediate";
            bool exists = false;
            try { files.SaveValues(output); }
            catch (IOException) { exists = true; }
            Check(exists && File.ReadAllBytes(output).AsSpan().SequenceEqual(written),"Keep an existing "+extension+" intact");
            using (var values = File.OpenRead(output)) files.LoadValues(values,xml);
            await Wait(()=>Town().Text=="Now");
        }
        var selector = dialog.GetVisualDescendants().OfType<ComboBox>().Single(x=>x.Name=="PdfFieldList");
        selector.SelectedIndex=3;
        await Wait(()=>dialog.GetVisualDescendants().OfType<Button>().Any(x=>x.Name=="PdfFieldFile"));
        Check(Town().Text=="C:/PRIVATE/path.txt" && dialog.GetVisualDescendants().OfType<TextBlock>()
            .Any(x=>x.Text?.Contains("Nur der Dateiname")==true),
            "Selecting a file requires explicit interaction and never opens a path from the form");
        Click(dialog.GetVisualDescendants().OfType<Button>().Single(x=>x.Name=="PdfApply"));
        await Wait(()=>app.OwnedWindows.Count==0 && Find<Button>(app,"PdfOptionsButton").IsEnabled);
        string saved = Path.Combine(folder,"import-"+Guid.NewGuid().ToString("N")+".pdf");
        await app.SaveFormAsync(saved);
        using var doc = PdfDocument.Open(saved);
        Check(doc.Fields.Single(f=>f.Name=="town").Values.Single()=="Now",
            "Persist imported field values only after applying and saving a new PDF");
    }
}
