using Avalonia.Controls;
using Avalonia.VisualTree;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckRedactionCopies(MainWindow app,string folder)
    {
        string input=Path.Combine(folder,"marked-for-removal.pdf");
        byte[] source=File.ReadAllBytes(input);
        await app.LoadAsync(input);
        var dialog=await Open(app,"Dokument");
        var pane=dialog.GetVisualDescendants().OfType<Expander>().Single(x=>x.Name=="PdfRedactionCopy");
        pane.IsExpanded=true;
        await Wait(()=>pane.GetVisualDescendants().OfType<Button>().Any(b=>b.Name=="PdfRedactionSave"));
        var save=pane.GetVisualDescendants().OfType<Button>().Single(b=>b.Name=="PdfRedactionSave");
        var confirm=pane.GetVisualDescendants().OfType<CheckBox>().Single(b=>b.Name=="PdfRedactionConfirm");
        var paint=pane.GetVisualDescendants().OfType<CheckBox>().Single(b=>b.Name=="PdfRedactionPaint");
        Check(!save.IsEnabled && paint.IsChecked!=true,"Default to black replacement and require user review");
        confirm.IsChecked=true;
        Check(save.IsEffectivelyEnabled,"Allow a separate removal copy after confirmation");
        paint.IsChecked=true;
        Check(!save.IsEnabled && confirm.IsChecked==false,"Review again after changing the overlay policy");
        dialog.Close();
        string target=Path.Combine(folder,"applied-"+Guid.NewGuid().ToString("N")+".pdf");
        try
        {
            await app.SaveRedactionsAsync(target,FreeSlate.Skia.PdfRedactionPaint.Black);
            using (var removed=PdfDocument.Open(target))
                Check(removed.Version=="2.0" && removed.PageCount==1 && removed.PendingRedactionCount==0 &&
                    removed.Attachments.Count==0 && removed.Text(1)=="","Reopen image-only removal copy without hidden data");
            bool blocked=false;
            try { await app.SaveRedactionsAsync(input,FreeSlate.Skia.PdfRedactionPaint.Black); }
            catch (IOException) { blocked=true; }
            Check(blocked && source.SequenceEqual(File.ReadAllBytes(input)),"Do not overwrite the source when applying redactions");
        }
        finally { if (File.Exists(target)) File.Delete(target); }
    }

    static async Task CheckProtectedCopies(MainWindow app,string folder)
    {
        string input=Path.Combine(folder,"dest.pdf");
        byte[] source=File.ReadAllBytes(input);
        await app.LoadAsync(input);
        var dialog=await Open(app,"Dokument");
        var pane=dialog.GetVisualDescendants().OfType<Expander>().Single(x=>x.Name=="PdfProtectedCopy");
        pane.IsExpanded=true;
        var controls=(MainWindow.ProtectedCopyControls)pane.Content!;
        Check(!controls.Save.IsEnabled && controls.Edition.SelectedIndex==0,"Default to PDF 2.0 and require both passwords");
        var fields=new[]{controls.User,controls.UserAgain,controls.Owner,controls.OwnerAgain};
        Check(fields.All(t=>t.PasswordChar=='●' && !t.IsUndoEnabled),"Mask both confirmations and disable password undo");
        foreach (var t in fields) t.Text="Preview";
        await Task.Delay(60);
        Check(!controls.Save.IsEnabled,"Equal owner and viewer passwords disable export");
        controls.Owner.Text="Private";
        await Task.Delay(60);
        Check(!controls.Save.IsEnabled,"Wait for both password confirmations");
        controls.OwnerAgain.Text="Private";
        controls.Copy.IsChecked=controls.Modify.IsChecked=controls.Annotate.IsChecked=false;
        controls.Print.SelectedIndex=1;
        controls.Links.IsChecked=true;
        await Wait(()=>controls.Save.IsEnabled);
        foreach (bool earlier in new[] {false,true})
        {
            controls.Edition.SelectedIndex=earlier ? 1 : 0;
            var protection=controls.Read();
            string target=Path.Combine(folder,"protection-"+Guid.NewGuid().ToString("N")+".pdf");
            await app.SaveProtectedAsync(target,protection);
            using var user=PdfDocument.Open(target,"Preview");
            using var admin=PdfDocument.Open(target,"Private");
            Check(user.AccessRights is {Principal:"User",CanPrint:true,CanPrintHighQuality:false,
                CanCopy:false,CanAssemble:false,CanFillForms:false} && user.Version==(earlier ? "1.7" : "2.0"),
                $"Only allow low resolution printing for PDF {user.Version}");
            Check(admin.AccessRights is {Principal:"Owner",CanCopy:true,CanModify:true} &&
                admin.Bookmarks.Single().Page==2 && admin.PageCount==2,"Reopen as owner with links");
            bool blocked=false;
            try { await app.SaveProtectedAsync(input,protection); }
            catch (IOException) { blocked=true; }
            Check(blocked && source.AsSpan().SequenceEqual(File.ReadAllBytes(input)),"Preserve the unmodified source");
        }
        dialog.Close();
        await Wait(()=>Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(fields.All(t=>string.IsNullOrEmpty(t.Text)),"Clear the four inputs on close");
    }
}
