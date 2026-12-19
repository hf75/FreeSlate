using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckRevisionCopies(MainWindow app,string folder)
    {
        using (var doc = PdfDocument.Open(Path.Combine(folder,"annotation-dates.pdf")))
        {
            var number = new TextBox { Text="1" };
            var notes = new MainWindow.NoteControls(doc,number,()=>1);
            var modified = notes.Children.OfType<ScrollViewer>().Select(x=>x.Content)
                .OfType<TextBlock>().Single(x=>x.Name=="PdfAnnotationDates");
            notes.ReadPage(1);
            Check(modified.Text!.Contains("Gestern nach der Sitzung") && modified.Text.Contains("D:20240102") &&
                modified.Text.Contains("1 · Link") && modified.Text.Contains("2 · Text"),
                "Show free text and PDF dates for links and notes");
            number.Text = "2";
            Check(string.IsNullOrEmpty(modified.Text),"Clear annotation modification text on page change");
        }
        var path = Path.Combine(folder,"dest.pdf");
        byte[] source = File.ReadAllBytes(path);
        string target = Path.Combine(folder,"revision-"+Guid.NewGuid().ToString("N")+".pdf");
        await app.LoadAsync(path);
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        var dialog = await Open(app,"Dokument");
        var pane = dialog.GetVisualDescendants().OfType<Expander>().Single(x => x.Name == "PdfNewRevision");
        pane.IsExpanded = true;
        await Wait(() => pane.GetVisualDescendants().OfType<MainWindow.RevisionControls>().Any());
        var controls = (MainWindow.RevisionControls)pane.Content!;
        T Get<T>(string name) where T:Control => controls.Children.Concat(controls.GetVisualDescendants().OfType<Control>())
            .OfType<T>().First(x => x.Name == name);
        Check(controls.Save.IsEnabled,"Offer an incremental save on a complete open document");
        Get<TextBox>("PdfEditPage").Text = "3";
        Get<ComboBox>("PdfEditRotation").SelectedIndex = 3;
        bool refused = false;
        try { _ = controls.Read(); } catch (ArgumentException) { refused = true; }
        Check(refused,"Reject a page outside the displayed document before the picker");
        Get<TextBox>("PdfEditPage").Text = "2";
        Get<CheckBox>("PdfEditTitle").IsChecked = true;
        Get<TextBox>("PdfRevisionTitle").Text = "Neue Fassung Ω";
        Get<CheckBox>("PdfAddNote").IsChecked = true;
        refused = false;
        try { _ = controls.Read(); } catch (ArgumentException) { refused = true; }
        Check(refused,"A note requires an explicit author and text");
        Get<TextBox>("PdfNoteAuthor").Text = "Ada";
        Get<TextBox>("PdfNoteText").Text = "Prüfen\nZweiter Absatz";
        Get<ComboBox>("PdfNotePosition").SelectedIndex = 4;
        var edit = controls.Read();
        Check(edit.Notes is [{ Page:2, Author:"Ada", ReplyTo:null }],
            "Create a note for the selected page without an implicit identity");
        Check(edit.Pages is [{ Page:2, Rotation:180 }] && edit.Metadata != null,
            "The document options collect an absolute angle and a title together");
        await app.SaveRevisionAsync(target,edit);
        using (var result = PdfDocument.Open(target))
        {
            var message = result.CommentThreads(2).Single().Messages.Single();
            Check(message.Author == "Ada" && message.Content == "Prüfen\rZweiter Absatz",
                "The saved note keeps the two paragraphs");
            var sheet = result.PageInfo(2);
            var locations = from angle in new[] { 0,90,180,270 }
                            from position in Enumerable.Range(0,5)
                            select (angle,position,box:MainWindow.NoteControls.Place(sheet,angle,position));
            bool located = locations.All(t =>
            {
                double left = Math.Max(sheet.MediaBox[0],sheet.CropBox[0]), bottom = Math.Max(sheet.MediaBox[1],sheet.CropBox[1]);
                double right = Math.Min(sheet.MediaBox[2],sheet.CropBox[2]), top = Math.Min(sheet.MediaBox[3],sheet.CropBox[3]);
                double x = t.box.Left, y = t.box.Top, size = t.box.Right-x;
                var (a,b,w,h) = t.angle switch
                {
                    90 => (y-bottom,x-left,top-bottom,right-left), 180 => (right-x,y-bottom,right-left,top-bottom),
                    270 => (top-y,right-x,top-bottom,right-left), _ => (x-left,top-y,right-left,top-bottom)
                };
                return a>0 && b>0 && a+size<w && b+size<h &&
                    (t.position switch
                    {
                        0 => a < w/2 && b < h/2, 1 => a > w/2 && b < h/2, 3 => a < w/2 && b > h/2,
                        4 => a > w/2 && b > h/2, _ => Math.Abs(2*a+size-w)+Math.Abs(2*b+size-h)<1e-6
                    });
            });
            Check(located && edit.Notes!.Single().Rectangle == MainWindow.NoteControls.Place(sheet,180,4),
                "All twenty icon placements account for paper rotation, crop and upright note pivot");
            Check(result.Revisions.Count == 2 && result.Title == "Neue Fassung Ω" &&
                result.PageInfo(2).Rotation == 180 && result.Bookmarks.Single().Page == 2 &&
                result.ReadPage(1).Annotations.Count(a => a.Type == "Link") == 12,
                "A single incremental save preserves interactive objects");
        }
        byte[] updated = File.ReadAllBytes(target);
        refused = false;
        try { await app.SaveRevisionAsync(target,edit); } catch (IOException) { refused = true; }
        Check(refused && File.ReadAllBytes(target).AsSpan().SequenceEqual(updated) &&
            updated.AsSpan().StartsWith(source) && File.ReadAllBytes(path).AsSpan().SequenceEqual(source),
            "A revision keeps the input prefix and refuses an existing destination");
        dialog.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        await app.LoadAsync(target);
        var after = await Open(app,"Dokument");
        Check(after.GetVisualDescendants().OfType<Button>().Any(b => b.Name == "PdfSaveRevision" && b.IsVisible),
            "The application offers access to both saves after reopening");
        pane = after.GetVisualDescendants().OfType<Expander>().Single(x => x.Name == "PdfNewRevision");
        pane.IsExpanded = true;
        await Wait(() => pane.GetVisualDescendants().OfType<MainWindow.RevisionControls>().Any());
        controls = (MainWindow.RevisionControls)pane.Content!;
        Get<TextBox>("PdfEditPage").Text = "2";
        controls.Notes.ReadPage(2);
        Check(Get<TextBlock>("PdfNoteHistory").Text?.Contains("Prüfen") == true,
            "The reopened document displays the stored thread");
        Get<CheckBox>("PdfAddNote").IsChecked = true;
        Get<ComboBox>("PdfNoteMode").SelectedIndex = 4;
        Get<TextBox>("PdfNoteAuthor").Text = "Ben";
        var approval = controls.Read();
        Check(approval.Notes is [{ Page:2, State:"Accepted", ReplyTo:not null }],
            "Use the selected thread as the target of an author review");
        Get<TextBox>("PdfEditPage").Text = "1";
        refused = false;
        try { _ = controls.Read(); } catch (ArgumentException) { refused = true; }
        Check(refused,"Never send a reply to the wrong page after a page switch");
        string reviewed = Path.Combine(folder,"reviewed-"+Guid.NewGuid().ToString("N")+".pdf");
        await app.SaveRevisionAsync(reviewed,approval);
        using (var verified = PdfDocument.Open(reviewed))
            Check(verified.Revisions.Count == 3 && verified.CommentThreads(2).Single().Messages is
                [{ Author:"Ada" },{ Author:"Ben", State:"Accepted", StateModel:"Review" }],
                "A second save leaves both participants in a single discussion");
        after.Close();
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        foreach (int level in new[] {2,3})
        {
            await app.LoadAsync(Path.Combine(folder,$"cert-note-{level}.pdf"));
            await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
            var signed = await Open(app,"Dokument");
            pane = signed.GetVisualDescendants().OfType<Expander>().Single(x => x.Name == "PdfNewRevision");
            pane.IsExpanded = true;
            await Wait(() => pane.GetVisualDescendants().OfType<MainWindow.RevisionControls>().Any());
            controls = (MainWindow.RevisionControls)pane.Content!;
            Check(controls.Notes.CanWrite == (level == 3),$"Offer comments according to certification level {level}");
            if (level == 3)
            {
                Get<CheckBox>("PdfAddNote").IsChecked = true;
                Get<TextBox>("PdfNoteAuthor").Text = "Ben";
                Get<TextBox>("PdfNoteText").Text = "A later note";
                Check(Get<TextBlock>("PdfSignedNoteHint").IsVisible,
                    "Warn that some validators flag a permitted note on a certified document");
                var path3 = Path.Combine(folder,"issued-"+Guid.NewGuid().ToString("N")+".pdf");
                await app.SaveRevisionAsync(path3,controls.Read());
                using var result = PdfDocument.Open(path3);
                Check(result.CheckSignatureChanges().Status == "Permitted" &&
                    result.Signatures.Single().Integrity == "Match" && result.CommentThreads(1).Count == 1,
                    "Verify annotation permission, signed prefix and discussion in a reopened viewer save");
            }
            signed.Close();
            await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        }
    }
}
