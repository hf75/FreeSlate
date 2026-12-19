namespace FreeSlate.Viewer;

public partial class MainWindow
{
    internal Task SaveStaticAsync(string target,bool pdf20 = false,bool navigation = false,bool replace = false)
    {
        if (view == null || !IsPdf(view.Path)) throw new InvalidOperationException("Kein PDF geöffnet.");
        return WritePdfAsync(view,target,pdf20:pdf20,navigation:navigation,replace:replace);
    }

    // Prepare the file next to the requested destination. A failed
    // render or write must not truncate an existing PDF. Replacement
    // is reserved for an existing file chosen in the export picker.
    internal static void SavePdfCopy(string target, bool replace, Action<Stream> write)
    {
        string path = Path.GetFullPath(target);
        string folder = Path.GetDirectoryName(path) ?? throw new IOException("Kein Zielverzeichnis.");
        string staging = Path.Combine(folder,".freeslate-"+Guid.NewGuid().ToString("N")+".tmp");
        bool created = false;
        try
        {
            using (var stream = File.Open(staging,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {
                created = true;
                write(stream);
                stream.Flush(flushToDisk:true);
            }
            File.Move(staging,path,replace);
            created = false;
        }
        finally
        {
            if (created)
            {
                try { File.Delete(staging); }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
            }
        }
    }
}
