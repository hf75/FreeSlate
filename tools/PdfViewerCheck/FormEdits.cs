using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckFormCopies(MainWindow app,string folder)
    {
        Window dialog = null!;
        T Get<T>(string name) where T : Control => dialog.GetVisualDescendants().OfType<T>().Single(x => x.Name == name);
        async Task Edit(string file)
        {
            await app.LoadAsync(Path.Combine(folder,file+".pdf"));
            await Task.Delay(150);
            dialog = await Open(app,"Formular");
            Check(Get<Button>("PdfSaveForm").IsEnabled, "An independent copy is available for "+file);
        }
        async Task<string> Apply()
        {
            Click(Get<Button>("PdfApply"));
            await Wait(() => app.OwnedWindows.Count == 0 && Find<Button>(app,"PdfOptionsButton").IsEnabled);
            await Task.Delay(180);
            string file = Path.Combine(folder,"saved-"+Guid.NewGuid().ToString("N")+".pdf");
            await app.SaveFormAsync(file);
            return file;
        }
        await app.LoadAsync(Path.Combine(folder,"signature-enrol.pdf"));
        await Task.Delay(150);
        dialog = await Open(app,"Formular");
        Check(Get<SelectableTextBlock>("PdfEnrollmentAddress").Text == "https://example.invalid/enrol" &&
            Get<Button>("PdfEnrollmentOpen").IsEnabled, "An unsigned field offers a separate user-initiated certificate link");
        dialog.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await Edit("invoice");
        Get<CheckBox>("PdfFormulas").IsChecked = true;
        var text = Get<TextBox>("PdfFieldValue");
        text.Text = "-1";
        Click(Get<Button>("PdfApply"));
        await Task.Delay(70);
        Check(app.OwnedWindows.Count == 1,"Range validation keeps an invalid entry in the form editor");
        text.Text = "25";
        string saved = await Apply();
        using (var doc = PdfDocument.Open(saved))
        {
            Check(doc.Fields.Single(f => f.Name == "total").Values.Single() == "503" &&
                doc.Revisions.Count == 2,"Computed values survive reload and saving");
            bool refused = false;
            try { await app.SaveFormAsync(saved); } catch (IOException) { refused = true; }
            Check(refused && File.ReadAllBytes(saved).AsSpan().StartsWith(File.ReadAllBytes(Path.Combine(folder,"invoice.pdf"))),
                "Existing files are protected and the original revision is identical");
        }
        await app.LoadAsync(saved);
        await Task.Delay(150);
        dialog = await Open(app,"Formular");
        Check(Get<TextBox>("PdfFieldValue").Text == "25","The saved revision opens in the application");
        dialog.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await Edit("options");
        var options = Get<ComboBox>("PdfFieldOptions");
        Check(!dialog.GetVisualDescendants().OfType<TextBox>().Any(x => x.Name=="PdfFieldValue"),
            "A closed choice combo has no free text editor");
        Check(options.SelectedIndex == 1,"A stale index cannot override the stored field value");
        options.SelectedIndex = 0;
        using (var doc = PdfDocument.Open(await Apply()))
            Check(doc.Fields[0].SelectedIndices.SequenceEqual([0]),"Preserve distinct items with the same export value");
        await Edit("options-edit");
        var editable = Get<ComboBox>("PdfFieldOptions");
        text = Get<TextBox>("PdfFieldValue");
        editable.SelectedIndex = 2;
        Check(text.Text == "C", "Selection updates the editable combo");
        text.Text = "Custom";
        await Wait(() => editable.SelectedIndex < 0);
        using (var doc = PdfDocument.Open(await Apply()))
            Check(doc.Fields[0].Values.SequenceEqual(["Custom"]) && doc.Fields[0].SelectedIndices.Count==0,
                "The edited combo commits text independently of a previous selection");
        await Edit("field-limit");
        text = Get<TextBox>("PdfFieldValue");
        text.Text = "WWWWWWWWWWWW";
        Click(Get<Button>("PdfApply"));
        await Task.Delay(70);
        Check(app.OwnedWindows.Count==1 && dialog.GetVisualDescendants().OfType<TextBlock>()
            .Any(x=>x.Text?.Contains("passt nicht in das Feld")==true), "Overflow is rejected in the field editor");
        text.Text = "ii";
        using (var doc = PdfDocument.Open(await Apply()))
            Check(doc.Fields[0].Values.SequenceEqual(["ii"]),"A shorter value fits after overflow was rejected");
        await Edit("options-large");
        var many = Get<ListBox>("PdfFieldOptions");
        var selector = Get<ComboBox>("PdfFieldList");
        Check(selector.SelectedItem?.ToString() == "Zugang" && AutomationProperties.GetName(many) == "Zugang",
            "The field name presented to the user and assistive tools is TU");
        many.SelectedIndex = 3005;
        Get<ComboBox>("PdfFieldList").SelectedIndex = 1;
        await Task.Delay(90);
        var pin = Get<TextBox>("PdfFieldValue");
        Check(pin.PasswordChar != '\0' && string.IsNullOrEmpty(pin.Text),"Password entry is masked");
        Check(selector.SelectedIndex == 1 && selector.SelectedItem?.ToString() == "Zugang" &&
            AutomationProperties.GetName(pin) == "Zugang", "Identical alternate names still address distinct controls");
        pin.Text = "secret-entry";
        using (var doc = PdfDocument.Open(await Apply()))
            Check(doc.Fields[0].Values.SequenceEqual(["entry-3005"]) && doc.Fields[1].Values.Count == 0,
                "Large list selection persists while password input is omitted");
        await Edit("dynamic");
        Check(app.Title?.Contains("XFA-Formular") == true,"XFA interaction is identified to the user");
        text = Get<TextBox>("PdfFieldValue");
        Check(text.Text == "Apples","Display the first repeated instance in the XFA editor");
        text.Text = "Oranges";
        using (var doc = PdfDocument.Open(await Apply()))
        {
            Check(doc.UsesXfaLayout && doc.Text(1).Split("Oranges").Length == 3,
                "Shared XFA displays use the same changed data");
            Check(doc.Fields.Count(f => f.Values.Contains("Oranges")) == 2 &&
                doc.XfaValues.Single(v => v.Name.EndsWith("item[0].product.title",StringComparison.Ordinal)).Value == "Oranges",
                "The saved PDF fields and XML agree");
        }
    }
}
