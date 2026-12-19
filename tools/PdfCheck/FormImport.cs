using FreeSlate;
using System.Text.Json;

// Synthetic local host. The path on the command line is the only file opened.
// The action's own address is never passed to a filesystem or network API.
sealed class FormImport(PdfDocument doc,bool allow) : IPdfActionHost
{
    PdfActionRequest? request;
    bool prevented;
    public bool Allow(PdfActionNotice action) => allow && action.Type == "ImportData" && request == null;
    public bool Handle(PdfActionRequest action)
    {
        request=action;
        try { doc.ApplyImportData(action,Stream.Null,PdfFormDataFormat.Fdf); }
        catch (InvalidOperationException) { prevented=true; }
        return true;
    }

    public static int Run(PdfDocument doc,string[] args)
    {
        var host=new FormImport(doc,args[2]!="blocked");
        var prior=JsonSerializer.Serialize(doc.Fields);
        string? failure=null;
        try
        {
            doc.DispatchAction(1,0,"A",host);
            if (host.request is { } action)
            {
                using var input=File.OpenRead(args[3]);
                if (args[2]=="values")
                {
                    var values=JsonSerializer.Deserialize<Dictionary<string,IReadOnlyList<string>>>(input)
                        ?? throw new InvalidDataException();
                    doc.ApplyImportData(action,values);
                }
                else doc.ApplyImportData(action,input,Enum.Parse<PdfFormDataFormat>(args[2],true));
                if (!input.CanRead) throw new InvalidOperationException("Input closed.");
            }
        }
        catch (Exception ex) { failure=ex.GetType().Name; }
        Console.WriteLine(JsonSerializer.Serialize(new
        {
            Offered=host.request!=null, Deferred=host.prevented, Failure=failure,
            Unchanged=prior==JsonSerializer.Serialize(doc.Fields),
            Fields=doc.Fields.Select(f=>new {f.Name,f.Values})
        }));
        return 0;
    }
}
