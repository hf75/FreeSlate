using System.Diagnostics;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Skia;

/// <summary>Office files as PDF, for what the exported pages have beside their drawing: links and bookmarks.</summary>
static class OfficeCheck
{
    // Fixed times and a fixed file name, so that equal pages give equal files.
    static readonly DateTime Printed = new(2026,1,2,3,4,5);

    static void Export(string path,Stream output,bool archive,bool bookmarks,bool hidden)
    {
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".pptx" or ".pptm" or ".ppsx" or ".odp" or ".odg": PdfExport.FromPptx(path,output,hidden:hidden,archive:archive,bookmarks:bookmarks); break;
            case ".xlsx" or ".xlsm" or ".ods": PdfExport.FromXlsx(path,output,printed:Printed,archive:archive,bookmarks:bookmarks); break;
            default: PdfExport.FromDocx(path,output,archive:archive,bookmarks:bookmarks); break;
        }
    }

    public static int Run(string[] args)
    {
        if (args.Skip(3).Any(a => a is not ("--archive" or "--without-bookmarks" or "--hidden"))) return 2;
        using var output = new FileStream(args[2],FileMode.CreateNew,FileAccess.Write);
        Export(args[1],output,args.Contains("--archive"),!args.Contains("--without-bookmarks"),args.Contains("--hidden"));
        return 0;
    }

    /// <summary>Exports every file a list names, one line of JSON for each: its source, its copy or its error, and the time.</summary>
    public static int Each(string list,string directory)
    {
        Directory.CreateDirectory(directory);
        var paths = File.ReadAllLines(list).Where(l => l.Length > 0).ToArray();
        var gate = new object();
        Parallel.For(0,paths.Length,new ParallelOptions { MaxDegreeOfParallelism = 8 },i =>
        {
            string path = paths[i], copy = Path.Combine(directory,$"{i:D4}.pdf");
            string? error = null;
            var watch = Stopwatch.StartNew();
            try
            {
                using var output = new FileStream(copy,FileMode.Create,FileAccess.Write);
                Export(path,output,archive:false,bookmarks:true,hidden:false);
            }
            catch (Exception e) when (e is not OutOfMemoryException) { error = $"{e.GetType().Name}: {e.Message}"; }
            if (error != null) File.Delete(copy);
            lock (gate) Console.WriteLine(JsonSerializer.Serialize(new { Source = path, Copy = error == null ? copy : null, Error = error, Milliseconds = watch.ElapsedMilliseconds }));
        });
        return 0;
    }
}
