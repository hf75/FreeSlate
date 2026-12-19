using Avalonia.Controls;
using FreeSlate;
using FreeSlate.Viewer;

internal static partial class ViewerCheck
{
    static async Task CheckStaticCopies(MainWindow app,string folder)
    {
        string input = Path.Combine(folder,"dest.pdf");
        byte[] source = File.ReadAllBytes(input);
        using var original = PdfDocument.Open(input);
        string name = "visual-"+Guid.NewGuid().ToString("N")+".pdf";
        string destination = Path.Combine(folder,name);
        await app.LoadAsync(input);
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        bool failed = false;
        try { await app.SaveStaticAsync(Path.Combine(folder,".","dest.pdf"),replace:true); }
        catch (IOException) { failed = true; }
        Check(failed && File.ReadAllBytes(input).AsSpan().SequenceEqual(source),
            "Refuse the source as an export destination");
        await app.SaveStaticAsync(destination);
        byte[] first = File.ReadAllBytes(destination);
        using (var plain = PdfDocument.Open(destination))
        {
            Check(plain.Version == "1.7" && plain.PageCount == 2 && plain.Size(2) == original.Size(2) &&
                plain.ReadPage(1).Annotations.Count == 0 && plain.Bookmarks.Count == 0 &&
                plain.Revisions.Count == 1,"Visual copy opens with rotated paper and no links");
        }
        failed = false;
        try { await app.SaveStaticAsync(destination,pdf20:true); }
        catch (IOException) { failed = true; }
        Check(failed && first.AsSpan().SequenceEqual(File.ReadAllBytes(destination)),
            "A new export cannot replace an existing file without the picker choice");
        failed = false;
        var before = Directory.GetFiles(folder,".freeslate-*.tmp").ToHashSet();
        try
        {
            MainWindow.SavePdfCopy(destination,true,output =>
            {
                output.Write("partial"u8);
                throw new IOException("Simulated interruption.");
            });
        }
        catch (IOException) { failed = true; }
        Check(failed && first.AsSpan().SequenceEqual(File.ReadAllBytes(destination)) &&
            before.SetEquals(Directory.GetFiles(folder,".freeslate-*.tmp")),
            "An interrupted export preserves the old destination and removes the scratch file");
        await app.SaveStaticAsync(destination,pdf20:true,navigation:true,replace:true);
        using (var linked = PdfDocument.Open(destination))
        {
            Check(linked.Version == "2.0" && linked.PageCount == 2 && linked.Size(2) == original.Size(2) &&
                linked.Bookmarks.Single().Page == 2 && linked.ReadPage(1).Annotations.Count(x => x.Type == "Link") == 12 &&
                linked.Revisions.Count == 1 && source.AsSpan().SequenceEqual(File.ReadAllBytes(input)),
                "Replacing a separate copy preserves local links and the input file");
        }
        await app.LoadAsync(destination);
        await Wait(() => Find<Button>(app,"PdfOptionsButton").IsEnabled);
        Check(app.Title?.Contains(name,StringComparison.OrdinalIgnoreCase) == true,
            "The application reopens the new edition");
    }
}
